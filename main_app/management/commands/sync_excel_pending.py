import time

from django.core.management.base import BaseCommand
from django.db import connection
from django.db.models import F
from django.utils import timezone

from main_app.models import TrainingRecord
from main_app.excel_utils import save_records_to_excel_batch


# Prevent two sync workers from running at the same time.
# This is a PostgreSQL advisory-lock key.
WORKER_LOCK_ID = 8122026


class Command(BaseCommand):
    help = (
        "Synchronize pending TrainingRecord rows "
        "from PostgreSQL to school Excel files in OneDrive."
    )

    def add_arguments(self, parser):
        parser.add_argument(
            "--once",
            action="store_true",
            help="Process current pending records once and exit.",
        )

        parser.add_argument(
            "--batch-size",
            type=int,
            default=50,
            help=(
                "Maximum number of records for one school "
                "per Excel upload. Default: 50."
            ),
        )

        parser.add_argument(
            "--sleep",
            type=int,
            default=5,
            help=(
                "Seconds to wait between polling cycles. "
                "Default: 5."
            ),
        )

        parser.add_argument(
            "--school",
            type=str,
            default=None,
            help=(
                "Optional school name. "
                "Useful for controlled testing."
            ),
        )

    # ---------------------------------------------------------
    # PostgreSQL advisory lock
    # ---------------------------------------------------------

    def _acquire_worker_lock(self):
        """
        Ensure only one sync worker is active.

        On PostgreSQL:
            True  -> lock acquired
            False -> another worker already owns it

        On non-PostgreSQL databases:
            allow execution for local development.
        """

        if connection.vendor != "postgresql":
            return True

        with connection.cursor() as cursor:
            cursor.execute(
                "SELECT pg_try_advisory_lock(%s)",
                [WORKER_LOCK_ID],
            )

            result = cursor.fetchone()

        return bool(result and result[0])

    def _release_worker_lock(self):
        if connection.vendor != "postgresql":
            return

        with connection.cursor() as cursor:
            cursor.execute(
                "SELECT pg_advisory_unlock(%s)",
                [WORKER_LOCK_ID],
            )

    # ---------------------------------------------------------
    # Convert DB model -> Excel payload
    # ---------------------------------------------------------

    @staticmethod
    def _record_to_payload(record):
        return {
            "training_id": record.id,
            "date": record.date,
            "time": record.time,
            "subject": record.subject,
            "student_name": record.student_name,
            "gender": record.gender,
            "grade": record.grade,
            "user_role": record.user_role,
            "school_operation_region":
                record.school_operation_region,
            "school_name": record.school_name,
            "class_name": record.class_name,
            "teacher_name": record.teacher_name,
            "auto_correct_score_points":
                record.auto_correct_score_points,

            "answers": [
                {
                    "question_number":
                        answer.question_number,
                    "answer_value":
                        answer.answer_value,
                }
                for answer in record.answers.all()
            ],
        }

    # ---------------------------------------------------------
    # Process one school
    # ---------------------------------------------------------

    def _process_school(
        self,
        school_name,
        batch_size,
    ):
        """
        Process at most batch_size pending records
        for one school.
        """

        records = list(
            TrainingRecord.objects
            .filter(
                excel_synced=False,
                school_name=school_name,
            )
            .prefetch_related("answers")
            .order_by(
                "created_at",
                "id",
            )[:batch_size]
        )

        if not records:
            return 0

        record_ids = [
            record.id
            for record in records
        ]

        # Count this as a synchronization attempt.
        TrainingRecord.objects.filter(
            id__in=record_ids
        ).update(
            excel_sync_attempts=(
                F("excel_sync_attempts") + 1
            )
        )

        payloads = [
            self._record_to_payload(record)
            for record in records
        ]

        self.stdout.write(
            f"[SYNC] school={school_name} "
            f"records={len(payloads)} "
            f"ids={record_ids[0]}..{record_ids[-1]}"
        )

        try:
            result = save_records_to_excel_batch(
                payloads
            )

            synced_ids = result.get(
                "synced_ids",
                [],
            )

            if not synced_ids:
                raise RuntimeError(
                    "Excel batch returned no synced IDs."
                )

            # IMPORTANT:
            # Mark records synced ONLY AFTER:
            # - successful OneDrive upload, OR
            # - confirmed training_id already exists in Excel.
            updated = (
                TrainingRecord.objects
                .filter(
                    id__in=synced_ids,
                    excel_synced=False,
                )
                .update(
                    excel_synced=True,
                    excel_sync_error="",
                    excel_synced_at=timezone.now(),
                )
            )

            self.stdout.write(
                self.style.SUCCESS(
                    f"[SYNC OK] "
                    f"school={school_name} "
                    f"records={updated}"
                )
            )

            return updated

        except Exception as exc:
            error_text = str(exc)

            # Keep error text bounded.
            if len(error_text) > 4000:
                error_text = error_text[:4000]

            # Records remain excel_synced=False,
            # so they can safely be retried later.
            TrainingRecord.objects.filter(
                id__in=record_ids,
                excel_synced=False,
            ).update(
                excel_sync_error=error_text
            )

            self.stderr.write(
                self.style.ERROR(
                    f"[SYNC FAILED] "
                    f"school={school_name} "
                    f"records={len(record_ids)} "
                    f"error={error_text}"
                )
            )

            return 0

    # ---------------------------------------------------------
    # One polling cycle
    # ---------------------------------------------------------

    def _run_cycle(
        self,
        batch_size,
        school_filter=None,
    ):
        pending = TrainingRecord.objects.filter(
            excel_synced=False
        )

        if school_filter:
            pending = pending.filter(
                school_name=school_filter
            )

        school_names = list(
            pending
            .order_by("school_name")
            .values_list(
                "school_name",
                flat=True,
            )
            .distinct()
        )

        if not school_names:
            return 0

        total_synced = 0

        for school_name in school_names:
            total_synced += self._process_school(
                school_name,
                batch_size,
            )

        return total_synced

    # ---------------------------------------------------------
    # Command entry point
    # ---------------------------------------------------------

    def handle(self, *args, **options):
        run_once = options["once"]
        batch_size = options["batch_size"]
        sleep_seconds = options["sleep"]
        school_filter = options["school"]

        if batch_size < 1:
            raise ValueError(
                "--batch-size must be at least 1."
            )

        if sleep_seconds < 1:
            raise ValueError(
                "--sleep must be at least 1."
            )

        if not self._acquire_worker_lock():
            self.stdout.write(
                self.style.WARNING(
                    "Another Excel sync worker is "
                    "already running. Exiting."
                )
            )
            return

        self.stdout.write(
            self.style.SUCCESS(
                "Excel synchronization worker started."
            )
        )

        if school_filter:
            self.stdout.write(
                f"School filter: {school_filter}"
            )

        try:
            while True:
                synced = self._run_cycle(
                    batch_size=batch_size,
                    school_filter=school_filter,
                )

                if synced:
                    self.stdout.write(
                        f"[CYCLE] synced={synced}"
                    )

                if run_once:
                    break

                time.sleep(
                    sleep_seconds
                )

        except KeyboardInterrupt:
            self.stdout.write(
                "\nExcel synchronization worker stopped."
            )

        finally:
            self._release_worker_lock()