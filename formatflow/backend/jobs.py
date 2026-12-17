import logging
import shutil
import threading
import time
import uuid
from concurrent.futures import Future, ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable

from .converters import ConversionError


LOGGER = logging.getLogger("formatflow.jobs")
JobTask = Callable[[Callable[[int], None]], tuple[Path, str]]


class JobQueueFullError(Exception):
    pass


class JobNotFoundError(Exception):
    pass


class JobConflictError(Exception):
    pass


@dataclass
class ConversionJob:
    job_id: str
    work_dir: Path
    task: JobTask
    status: str = "queued"
    progress: int = 0
    created_at: float = field(default_factory=time.time)
    updated_at: float = field(default_factory=time.time)
    error: str | None = None
    output_path: Path | None = None
    download_name: str | None = None
    future: Future[None] | None = None


class JobManager:
    def __init__(
        self,
        max_workers: int = 2,
        max_active_jobs: int = 8,
        retention_seconds: int = 3600,
    ) -> None:
        self._executor = ThreadPoolExecutor(max_workers=max_workers, thread_name_prefix="formatflow")
        self._max_active_jobs = max_active_jobs
        self._retention_seconds = retention_seconds
        self._lock = threading.RLock()
        self._jobs: dict[str, ConversionJob] = {}
        self._reservations: set[str] = set()
        self._stop_cleanup = threading.Event()
        self._cleanup_thread = threading.Thread(
            target=self._cleanup_loop,
            name="formatflow-cleanup",
            daemon=True,
        )
        self._cleanup_thread.start()

    def reserve(self) -> str:
        self._cleanup_expired()
        with self._lock:
            self._ensure_capacity_locked()
            reservation_id = str(uuid.uuid4())
            self._reservations.add(reservation_id)
            return reservation_id

    def release(self, reservation_id: str) -> None:
        with self._lock:
            self._reservations.discard(reservation_id)

    def submit(
        self,
        work_dir: Path,
        task: JobTask,
        reservation_id: str | None = None,
    ) -> dict[str, object]:
        self._cleanup_expired()
        with self._lock:
            if reservation_id is None:
                self._ensure_capacity_locked()
            elif reservation_id not in self._reservations:
                raise JobConflictError("The upload reservation is missing or expired.")
            else:
                self._reservations.remove(reservation_id)
            job = ConversionJob(job_id=str(uuid.uuid4()), work_dir=work_dir, task=task)
            self._jobs[job.job_id] = job
            job.future = self._executor.submit(self._run, job.job_id)
            return self._public_job(job)

    def ensure_capacity(self) -> None:
        self._cleanup_expired()
        with self._lock:
            self._ensure_capacity_locked()

    def stats(self) -> dict[str, int]:
        self._cleanup_expired()
        with self._lock:
            counts = {status: 0 for status in ("queued", "running", "succeeded", "failed", "cancelled")}
            for job in self._jobs.values():
                counts[job.status] += 1
            counts["active_limit"] = self._max_active_jobs
            counts["reserved_uploads"] = len(self._reservations)
            return counts

    def get(self, job_id: str) -> dict[str, object]:
        self._cleanup_expired()
        with self._lock:
            return self._public_job(self._get_locked(job_id))

    def get_output(self, job_id: str) -> tuple[Path, str]:
        self._cleanup_expired()
        with self._lock:
            job = self._get_locked(job_id)
            if job.status != "succeeded" or job.output_path is None or job.download_name is None:
                raise JobConflictError("This job has no completed output to download.")
            if not job.output_path.is_file():
                raise JobNotFoundError("The job output has expired.")
            job.updated_at = time.time()
            return job.output_path, job.download_name

    def cancel(self, job_id: str) -> dict[str, object]:
        self._cleanup_expired()
        with self._lock:
            job = self._get_locked(job_id)
            if job.status != "queued":
                raise JobConflictError("Only queued jobs can be cancelled.")
            if job.future is None or not job.future.cancel():
                raise JobConflictError("The job has started and can no longer be cancelled.")
            job.status = "cancelled"
            job.progress = 0
            job.updated_at = time.time()
            return self._public_job(job)

    def retry(self, job_id: str) -> dict[str, object]:
        self._cleanup_expired()
        with self._lock:
            job = self._get_locked(job_id)
            if job.status not in {"failed", "cancelled"}:
                raise JobConflictError("Only failed or cancelled jobs can be retried.")
            self._ensure_capacity_locked()
            job.status = "queued"
            job.progress = 0
            job.error = None
            job.output_path = None
            job.download_name = None
            job.updated_at = time.time()
            job.future = self._executor.submit(self._run, job.job_id)
            return self._public_job(job)

    def close(self) -> None:
        self._stop_cleanup.set()
        self._cleanup_thread.join(timeout=2)
        cancelled_dirs = []
        with self._lock:
            self._reservations.clear()
            for job in self._jobs.values():
                if job.status == "queued" and job.future is not None and job.future.cancel():
                    job.status = "cancelled"
                    job.updated_at = time.time()
                    cancelled_dirs.append(job.work_dir)
        for work_dir in cancelled_dirs:
            shutil.rmtree(work_dir, ignore_errors=True)
        self._executor.shutdown(wait=True, cancel_futures=True)

    def _run(self, job_id: str) -> None:
        with self._lock:
            job = self._jobs.get(job_id)
            if job is None or job.status != "queued":
                return
            job.status = "running"
            job.updated_at = time.time()

        try:
            output_path, download_name = job.task(lambda progress: self._set_progress(job_id, progress))
            if not output_path.is_file():
                raise FileNotFoundError("The conversion did not create an output file.")
            with self._lock:
                current = self._jobs.get(job_id)
                if current is None:
                    return
                current.output_path = output_path
                current.download_name = download_name
                current.status = "succeeded"
                current.progress = 100
                current.updated_at = time.time()
        except ConversionError as error:
            with self._lock:
                current = self._jobs.get(job_id)
                if current is not None:
                    current.status = "failed"
                    current.error = str(error)
                    current.updated_at = time.time()
        except Exception:
            LOGGER.exception("Conversion job %s failed", job_id)
            with self._lock:
                current = self._jobs.get(job_id)
                if current is not None:
                    current.status = "failed"
                    current.error = "Conversion failed unexpectedly. Please retry or try another file."
                    current.updated_at = time.time()

    def _set_progress(self, job_id: str, progress: int) -> None:
        with self._lock:
            job = self._jobs.get(job_id)
            if job is not None and job.status == "running":
                job.progress = max(job.progress, min(99, max(0, progress)))
                job.updated_at = time.time()

    def _ensure_capacity_locked(self) -> None:
        active = sum(job.status in {"queued", "running"} for job in self._jobs.values())
        if active + len(self._reservations) >= self._max_active_jobs:
            raise JobQueueFullError("The conversion queue is full. Please try again shortly.")

    def _get_locked(self, job_id: str) -> ConversionJob:
        job = self._jobs.get(job_id)
        if job is None:
            raise JobNotFoundError("This job does not exist or has expired.")
        return job

    def _cleanup_loop(self) -> None:
        interval = min(300, max(30, self._retention_seconds // 4))
        while not self._stop_cleanup.wait(interval):
            self._cleanup_expired()

    def _cleanup_expired(self) -> None:
        cutoff = time.time() - self._retention_seconds
        with self._lock:
            expired = [
                job_id
                for job_id, job in self._jobs.items()
                if job.status not in {"queued", "running"} and job.updated_at < cutoff
            ]
            work_dirs = [self._jobs.pop(job_id).work_dir for job_id in expired]
        for work_dir in work_dirs:
            shutil.rmtree(work_dir, ignore_errors=True)

    @staticmethod
    def _public_job(job: ConversionJob) -> dict[str, object]:
        return {
            "job_id": job.job_id,
            "status": job.status,
            "progress": job.progress,
            "error": job.error,
            "created_at": datetime.fromtimestamp(job.created_at, timezone.utc).isoformat(),
            "updated_at": datetime.fromtimestamp(job.updated_at, timezone.utc).isoformat(),
            "download_url": f"/api/jobs/{job.job_id}/download" if job.status == "succeeded" else None,
            "can_cancel": job.status == "queued",
            "can_retry": job.status in {"failed", "cancelled"},
        }
