import tempfile
import threading
import time
import unittest
from pathlib import Path

from backend.jobs import JobConflictError, JobManager, JobNotFoundError, JobQueueFullError


class JobManagerTests(unittest.TestCase):
    def test_queued_job_can_be_cancelled_and_retried(self):
        manager = JobManager(max_workers=1, max_active_jobs=2, retention_seconds=60)
        first_started = threading.Event()
        release_first = threading.Event()
        deadline = time.monotonic() + 5

        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            first_dir = root / "first"
            second_dir = root / "second"
            first_dir.mkdir()
            second_dir.mkdir()

            def first_task(progress):
                first_started.set()
                if not release_first.wait(5):
                    raise TimeoutError("test worker timed out")
                output = first_dir / "result.txt"
                output.write_text("first", encoding="utf-8")
                return output, "first.txt"

            def second_task(progress):
                output = second_dir / "result.txt"
                output.write_text("second", encoding="utf-8")
                return output, "second.txt"

            try:
                first_job = manager.submit(first_dir, first_task)
                self.assertTrue(first_started.wait(2))
                second_job = manager.submit(second_dir, second_task)
                cancelled = manager.cancel(second_job["job_id"])
                self.assertEqual(cancelled["status"], "cancelled")
                with self.assertRaises(JobConflictError):
                    manager.get_output(second_job["job_id"])

                release_first.set()
                while manager.get(first_job["job_id"])["status"] != "succeeded":
                    if time.monotonic() > deadline:
                        self.fail("first job did not finish")
                    time.sleep(0.01)

                retried = manager.retry(second_job["job_id"])
                self.assertEqual(retried["status"], "queued")
                while manager.get(second_job["job_id"])["status"] != "succeeded":
                    if time.monotonic() > deadline:
                        self.fail("retried job did not finish")
                    time.sleep(0.01)
                output, filename = manager.get_output(second_job["job_id"])
                self.assertEqual(filename, "second.txt")
                self.assertEqual(output.read_text(encoding="utf-8"), "second")
            finally:
                release_first.set()
                manager.close()

    def test_active_job_limit_rejects_new_work(self):
        manager = JobManager(max_workers=1, max_active_jobs=1, retention_seconds=60)
        started = threading.Event()
        release = threading.Event()

        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            work_dir = root / "work"
            work_dir.mkdir()

            def blocking_task(progress):
                started.set()
                release.wait(5)
                output = work_dir / "result.txt"
                output.write_text("done", encoding="utf-8")
                return output, "result.txt"

            try:
                manager.submit(work_dir, blocking_task)
                self.assertTrue(started.wait(2))
                with self.assertRaises(JobQueueFullError):
                    manager.ensure_capacity()
            finally:
                release.set()
                manager.close()

    def test_upload_reservations_consume_queue_capacity(self):
        manager = JobManager(max_workers=1, max_active_jobs=1, retention_seconds=60)
        try:
            reservation = manager.reserve()
            with self.assertRaises(JobQueueFullError):
                manager.ensure_capacity()
            manager.release(reservation)
            manager.ensure_capacity()
        finally:
            manager.close()

    def test_expired_job_output_is_removed(self):
        manager = JobManager(max_workers=1, max_active_jobs=1, retention_seconds=1)
        with tempfile.TemporaryDirectory() as temporary_directory:
            work_dir = Path(temporary_directory) / "job"
            work_dir.mkdir()
            output = work_dir / "result.txt"

            def task(progress):
                output.write_text("done", encoding="utf-8")
                return output, "result.txt"

            try:
                job = manager.submit(work_dir, task)
                deadline = time.monotonic() + 2
                while manager.get(job["job_id"])["status"] != "succeeded":
                    if time.monotonic() > deadline:
                        self.fail("job did not finish")
                    time.sleep(0.01)
                time.sleep(1.05)
                with self.assertRaises(JobNotFoundError):
                    manager.get(job["job_id"])
                self.assertFalse(work_dir.exists())
            finally:
                manager.close()


if __name__ == "__main__":
    unittest.main()
