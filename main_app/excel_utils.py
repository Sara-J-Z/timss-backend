import hashlib
import os
import re
import threading
import time
import uuid
from contextlib import contextmanager

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

from main_app.services.graph_upload_session import (
    GraphUploadSessionClient,
    WorkbookConflictError,
)


EXCEL_DIR = os.path.join(os.getcwd(), "excel_files")
LOCK_DIR = os.path.join(EXCEL_DIR, ".locks")

os.makedirs(EXCEL_DIR, exist_ok=True)
os.makedirs(LOCK_DIR, exist_ok=True)


# In-process lock per school.
_SCHOOL_LOCKS: dict[str, threading.Lock] = {}


# OneDrive/SharePoint-invalid path characters.
_INVALID_PATH_CHARS = set('\\/:*?"<>|')


BASE_HEADERS = [
    "date",
    "time",
    "student_name",
    "gender",
    "grade",
    "user_role",
    "class_name",
    "teacher_name",
    "school_operation_region",
    "auto_correct_score_points",
]


def safe_name(name: str) -> str:
    """
    Validate a school name before using it as a local/remote path segment.
    """

    value = str(name or "").strip()

    if not value or value in {".", ".."} or ".." in value:
        raise ValueError(f"Unsafe school_name: {name!r}")

    if any(ch in value for ch in _INVALID_PATH_CHARS):
        raise ValueError(
            f"Invalid character in school_name: {name!r}"
        )

    if value.endswith(".") or value.endswith(" "):
        raise ValueError(
            f"Unsafe school_name ending: {name!r}"
        )

    return value[:120]


def safe_sheet_name(name: str) -> str:
    r"""
    Excel sheet rules:
    - max length 31
    - cannot contain: \ / ? * : [ ]
    """

    name = (name or "Sheet1").strip()
    name = re.sub(r"\s+", "_", name)
    name = re.sub(r"[\\/*?:\[\]]", "-", name)

    return name[:31] or "Sheet1"


def _get_lock_for_school(
    safe_school: str,
) -> threading.Lock:
    """
    Return the in-process lock for this school.
    """

    if safe_school not in _SCHOOL_LOCKS:
        _SCHOOL_LOCKS[safe_school] = threading.Lock()

    return _SCHOOL_LOCKS[safe_school]


@contextmanager
def _cross_process_school_lock(
    safe_school: str,
    timeout_seconds: int = 300,
    stale_after_seconds: int = 600,
):
    """
    Coordinate same-school writes across Gunicorn worker processes
    on the same Render instance using an atomic lock file.
    """

    digest = hashlib.sha256(
        safe_school.encode("utf-8")
    ).hexdigest()

    lock_path = os.path.join(
        LOCK_DIR,
        f"{digest}.lock",
    )

    deadline = time.monotonic() + timeout_seconds
    fd = None

    while True:
        try:
            fd = os.open(
                lock_path,
                os.O_CREAT | os.O_EXCL | os.O_WRONLY,
            )

            os.write(
                fd,
                (
                    f"pid={os.getpid()} "
                    f"created={time.time()}"
                ).encode("utf-8"),
            )

            break

        except FileExistsError:

            try:
                age = (
                    time.time()
                    - os.path.getmtime(lock_path)
                )

                if age > stale_after_seconds:
                    os.remove(lock_path)
                    continue

            except FileNotFoundError:
                continue

            if time.monotonic() >= deadline:
                raise TimeoutError(
                    "Timed out waiting for Excel lock "
                    f"for school: {safe_school}"
                )

            time.sleep(0.2)

    try:
        yield

    finally:
        if fd is not None:
            try:
                os.close(fd)
            except OSError:
                pass

        try:
            os.remove(lock_path)
        except FileNotFoundError:
            pass


def _style_header_cell(cell):
    cell.font = Font(
        bold=True,
        color="FFFFFF",
    )

    cell.fill = PatternFill(
        start_color="4F81BD",
        end_color="4F81BD",
        fill_type="solid",
    )

    cell.alignment = Alignment(
        horizontal="center",
        vertical="center",
    )


def _style_data_row(
    ws,
    row_number: int,
):
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    fill_color = (
        "DCE6F1"
        if row_number % 2 == 0
        else "FFFFFF"
    )

    for cell in ws[row_number]:

        cell.border = thin_border

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
        )

        cell.fill = PatternFill(
            start_color=fill_color,
            end_color=fill_color,
            fill_type="solid",
        )


def _ensure_headers(
    ws,
    answers: list[dict],
    include_training_id: bool = False,
) -> list[str]:
    """
    Return worksheet headers and append newly seen columns safely.

    Important:
    - Existing column order is NEVER changed.
    - Existing headers are preserved.
    - New question columns are appended only when needed.
    - training_id is appended only for DB-backed records.
    - No existing Excel column is shifted.
    """

    if (
        ws.max_row < 1
        or ws.cell(row=1, column=1).value is None
    ):
        current_headers = []

    else:
        current_headers = [
            ws.cell(
                row=1,
                column=col,
            ).value
            for col in range(
                1,
                ws.max_column + 1,
            )
        ]

    # New worksheet
    if not current_headers:

        current_headers = list(BASE_HEADERS)

        for col_num, header in enumerate(
            current_headers,
            1,
        ):
            ws.cell(
                row=1,
                column=col_num,
                value=header,
            )

    # Add newly seen question columns.
    for ans in answers:

        q = ans.get("question_number")

        if q and q not in current_headers:

            current_headers.append(q)

            ws.cell(
                row=1,
                column=len(current_headers),
                value=q,
            )

    # Add training_id at the END only.
    if (
        include_training_id
        and "training_id" not in current_headers
    ):

        current_headers.append(
            "training_id"
        )

        ws.cell(
            row=1,
            column=len(current_headers),
            value="training_id",
        )

    # Header formatting
    for col_num, header in enumerate(
        current_headers,
        1,
    ):

        cell = ws.cell(
            row=1,
            column=col_num,
        )

        if cell.value is None:
            cell.value = header

        _style_header_cell(cell)

        ws.column_dimensions[
            cell.column_letter
        ].width = 25

    return current_headers


def _training_id_exists(
    ws,
    headers: list[str],
    training_id,
) -> bool:
    """
    Check whether a PostgreSQL TrainingRecord ID already exists
    in this worksheet.

    Prevents duplicate rows during retries.
    """

    if training_id is None:
        return False

    if "training_id" not in headers:
        return False

    training_id_column = (
        headers.index("training_id") + 1
    )

    expected = str(
        training_id
    ).strip()

    for row_number in range(
        2,
        ws.max_row + 1,
    ):

        existing = ws.cell(
            row=row_number,
            column=training_id_column,
        ).value

        if (
            existing is not None
            and str(existing).strip() == expected
        ):
            return True

    return False


def save_to_excel(
    data: dict,
    max_conflict_retries: int = 5,
):
    """
    Safely append ONE training record to the school's workbook.

    Safety rules:

    1. Always download the latest workbook first.
    2. Create a workbook ONLY after a confirmed 404.
    3. Never reuse an old local workbook.
    4. training_id prevents duplicate rows.
    5. If Graph returns 409/412:
         - discard local workbook,
         - download latest OneDrive workbook,
         - append the row again,
         - upload again.
    """

    school_name = data.get(
        "school_name",
        "",
    )

    subject_raw = data.get(
        "subject",
        "UnknownSubject",
    )

    subject = safe_sheet_name(
        subject_raw
    )

    safe_school = safe_name(
        school_name
    )

    remote_folder = safe_school
    remote_filename = f"{safe_school}.xlsx"

    thread_lock = _get_lock_for_school(
        safe_school
    )

    # ---------------------------------------------------------
    # Protect same-school work on this service.
    # ---------------------------------------------------------
    with thread_lock:

        with _cross_process_school_lock(
            safe_school
        ):

            # -------------------------------------------------
            # FULL operation retries.
            #
            # A conflict means the workbook changed after our
            # download. Therefore we repeat the WHOLE operation.
            # -------------------------------------------------
            for conflict_attempt in range(
                1,
                max_conflict_retries + 1,
            ):

                client = GraphUploadSessionClient()

                school_hash = hashlib.sha256(
                    safe_school.encode("utf-8")
                ).hexdigest()

                temp_filename = (
                    f"{school_hash}-"
                    f"{uuid.uuid4().hex}.xlsx"
                )

                file_path = os.path.join(
                    EXCEL_DIR,
                    temp_filename,
                )

                wb = None

                try:

                    # -----------------------------------------
                    # ALWAYS download latest OneDrive workbook.
                    # Only confirmed 404 may create a new file.
                    # -----------------------------------------
                    downloaded = client.download_file(
                        remote_folder,
                        remote_filename,
                        file_path,
                    )

                    if downloaded:

                        print(
                            "[OneDrive] Downloaded current "
                            "workbook before updating."
                        )

                        wb = openpyxl.load_workbook(
                            file_path
                        )

                    else:

                        print(
                            "[OneDrive] Workbook not found "
                            "(404). Creating a new workbook."
                        )

                        wb = openpyxl.Workbook()

                        default_sheet = wb.active
                        wb.remove(default_sheet)

                    # -----------------------------------------
                    # Load or create subject sheet.
                    # -----------------------------------------
                    if subject in wb.sheetnames:

                        ws = wb[subject]

                    else:

                        ws = wb.create_sheet(
                            title=subject
                        )

                    answers = (
                        data.get(
                            "answers",
                            [],
                        )
                        or []
                    )

                    training_id = data.get(
                        "training_id"
                    )

                    headers = _ensure_headers(
                        ws,
                        answers,
                        include_training_id=(
                            training_id is not None
                        ),
                    )

                    # -----------------------------------------
                    # Duplicate protection.
                    # -----------------------------------------
                    if _training_id_exists(
                        ws,
                        headers,
                        training_id,
                    ):

                        print(
                            "[Excel Sync] "
                            f"training_id={training_id} "
                            "already exists. "
                            "Skipping duplicate."
                        )

                        return {
                            "status": "already_exists",
                            "training_id": training_id,
                        }

                    base_values = {
                        "date": data.get(
                            "date"
                        ),
                        "time": data.get(
                            "time"
                        ),
                        "student_name": data.get(
                            "student_name"
                        ),
                        "gender": data.get(
                            "gender"
                        ),
                        "grade": data.get(
                            "grade"
                        ),
                        "user_role": data.get(
                            "user_role"
                        ),
                        "class_name": data.get(
                            "class_name"
                        ),
                        "teacher_name": data.get(
                            "teacher_name"
                        ),
                        "school_operation_region": data.get(
                            "school_operation_region"
                        ),
                        "auto_correct_score_points": data.get(
                            "auto_correct_score_points"
                        ),
                        "training_id": training_id,
                    }

                    answer_values = {
                        ans.get(
                            "question_number"
                        ): ans.get(
                            "answer_value"
                        )
                        for ans in answers
                        if ans.get(
                            "question_number"
                        )
                    }

                    # Append strictly by header name.
                    row_values = [
                        base_values.get(
                            header,
                            answer_values.get(
                                header
                            ),
                        )
                        for header in headers
                    ]

                    ws.append(
                        row_values
                    )

                    _style_data_row(
                        ws,
                        ws.max_row,
                    )

                    # -----------------------------------------
                    # Save temporary local workbook.
                    # -----------------------------------------
                    wb.save(
                        file_path
                    )

                    wb.close()
                    wb = None

                    # -----------------------------------------
                    # Upload.
                    #
                    # The Graph client uses item ID + eTag
                    # for an existing workbook.
                    # -----------------------------------------
                    result = client.upload_large_file(
                        local_path=file_path,
                        remote_folder=remote_folder,
                        remote_filename=remote_filename,
                        chunk_size_mb=10,
                        max_retries=4,
                    )

                    print(
                        "[OneDrive Upload] Success. "
                        f"training_id={training_id}"
                    )

                    return result

                # ---------------------------------------------
                # CRITICAL SAFETY CASE
                #
                # The workbook changed after our download.
                # NEVER retry using this stale local file.
                # ---------------------------------------------
                except WorkbookConflictError as exc:

                    print(
                        "[Excel Sync Conflict] "
                        f"status={exc.status_code} "
                        f"school={safe_school} "
                        f"training_id={data.get('training_id')} "
                        f"attempt="
                        f"{conflict_attempt}/"
                        f"{max_conflict_retries}"
                    )

                    if (
                        conflict_attempt
                        >= max_conflict_retries
                    ):
                        print(
                            "[Excel Sync Conflict] "
                            "Maximum full-operation retries "
                            "reached."
                        )

                        raise

                    # Small backoff before re-downloading
                    # the newest workbook.
                    wait = min(
                        2 ** (conflict_attempt - 1),
                        10,
                    )

                    print(
                        "[Excel Sync Conflict] "
                        "Discarding stale workbook and "
                        f"re-downloading after {wait}s."
                    )

                    time.sleep(wait)

                    # Continue causes a brand-new client,
                    # brand-new temp file and fresh download.
                    continue

                except Exception as exc:

                    print(
                        "[Excel/OneDrive Error] "
                        f"{exc}"
                    )

                    raise

                finally:

                    # -----------------------------------------
                    # Close workbook if needed.
                    # -----------------------------------------
                    if wb is not None:

                        try:
                            wb.close()

                        except Exception:
                            pass

                    # -----------------------------------------
                    # ALWAYS delete temporary workbook.
                    #
                    # This is especially important after
                    # 409/412 because that copy is stale.
                    # -----------------------------------------
                    try:

                        if os.path.exists(
                            file_path
                        ):

                            os.remove(
                                file_path
                            )

                            print(
                                "[CLEANUP] Temp file deleted: "
                                f"{file_path}"
                            )

                    except Exception as cleanup_error:

                        print(
                            "[CLEANUP WARNING] "
                            "Could not delete temp file: "
                            f"{cleanup_error}"
                        )

            raise RuntimeError(
                "Excel synchronization failed "
                "after conflict retries."
            )

def save_records_to_excel_batch(
    records: list[dict],
    max_conflict_retries: int = 5,
):
    """
    Synchronize multiple PostgreSQL records for ONE school
    using a single workbook download/upload cycle.

    Safety:
    - All records must belong to the same school.
    - Always downloads the latest workbook first.
    - Only confirmed 404 creates a new workbook.
    - training_id prevents duplicate rows.
    - 409/412 discards the whole local workbook and starts again
      from the newest OneDrive copy.
    """

    if not records:
        return {
            "status": "empty",
            "synced_ids": [],
        }

    # ---------------------------------------------------------
    # Validate that every record belongs to the SAME school.
    # ---------------------------------------------------------
    first_school = safe_name(
        records[0].get("school_name", "")
    )

    for record in records:
        record_school = safe_name(
            record.get("school_name", "")
        )

        if record_school != first_school:
            raise ValueError(
                "Batch synchronization received records "
                "from more than one school."
            )

        if record.get("training_id") is None:
            raise ValueError(
                "Batch synchronization requires training_id "
                "for every record."
            )

    safe_school = first_school

    remote_folder = safe_school
    remote_filename = f"{safe_school}.xlsx"

    thread_lock = _get_lock_for_school(
        safe_school
    )

    # ---------------------------------------------------------
    # One school workbook at a time.
    # ---------------------------------------------------------
    with thread_lock:

        with _cross_process_school_lock(
            safe_school
        ):

            for conflict_attempt in range(
                1,
                max_conflict_retries + 1,
            ):

                client = GraphUploadSessionClient()

                school_hash = hashlib.sha256(
                    safe_school.encode("utf-8")
                ).hexdigest()

                temp_filename = (
                    f"{school_hash}-"
                    f"{uuid.uuid4().hex}.xlsx"
                )

                file_path = os.path.join(
                    EXCEL_DIR,
                    temp_filename,
                )

                wb = None

                try:

                    # -------------------------------------------------
                    # Download ONE latest workbook for the whole batch.
                    # -------------------------------------------------
                    downloaded = client.download_file(
                        remote_folder,
                        remote_filename,
                        file_path,
                    )

                    if downloaded:

                        print(
                            "[Batch Sync] Downloaded current workbook "
                            f"for school={safe_school}"
                        )

                        wb = openpyxl.load_workbook(
                            file_path
                        )

                    else:

                        print(
                            "[Batch Sync] Workbook not found (404). "
                            "Creating new workbook for "
                            f"school={safe_school}"
                        )

                        wb = openpyxl.Workbook()

                        default_sheet = wb.active
                        wb.remove(default_sheet)

                    synced_ids = []
                    added_ids = []
                    already_exists_ids = []

                    # -------------------------------------------------
                    # Apply every pending DB record to this ONE workbook.
                    # -------------------------------------------------
                    for data in records:

                        training_id = data.get(
                            "training_id"
                        )

                        subject = safe_sheet_name(
                            data.get(
                                "subject",
                                "UnknownSubject",
                            )
                        )

                        if subject in wb.sheetnames:
                            ws = wb[subject]

                        else:
                            ws = wb.create_sheet(
                                title=subject
                            )

                        answers = (
                            data.get(
                                "answers",
                                [],
                            )
                            or []
                        )

                        headers = _ensure_headers(
                            ws,
                            answers,
                            include_training_id=True,
                        )

                        # ---------------------------------------------
                        # Already present in current OneDrive workbook.
                        # Treat as successfully synchronized.
                        # ---------------------------------------------
                        if _training_id_exists(
                            ws,
                            headers,
                            training_id,
                        ):

                            already_exists_ids.append(
                                training_id
                            )

                            synced_ids.append(
                                training_id
                            )

                            print(
                                "[Batch Sync] "
                                f"training_id={training_id} "
                                "already exists. Skipping duplicate."
                            )

                            continue

                        base_values = {
                            "date": data.get(
                                "date"
                            ),
                            "time": data.get(
                                "time"
                            ),
                            "student_name": data.get(
                                "student_name"
                            ),
                            "gender": data.get(
                                "gender"
                            ),
                            "grade": data.get(
                                "grade"
                            ),
                            "user_role": data.get(
                                "user_role"
                            ),
                            "class_name": data.get(
                                "class_name"
                            ),
                            "teacher_name": data.get(
                                "teacher_name"
                            ),
                            "school_operation_region": data.get(
                                "school_operation_region"
                            ),
                            "auto_correct_score_points": data.get(
                                "auto_correct_score_points"
                            ),
                            "training_id": training_id,
                        }

                        answer_values = {
                            answer.get(
                                "question_number"
                            ): answer.get(
                                "answer_value"
                            )
                            for answer in answers
                            if answer.get(
                                "question_number"
                            )
                        }

                        row_values = [
                            base_values.get(
                                header,
                                answer_values.get(
                                    header
                                ),
                            )
                            for header in headers
                        ]

                        ws.append(
                            row_values
                        )

                        _style_data_row(
                            ws,
                            ws.max_row,
                        )

                        added_ids.append(
                            training_id
                        )

                        synced_ids.append(
                            training_id
                        )

                    # -------------------------------------------------
                    # Nothing new to upload.
                    #
                    # All records were already present in Excel.
                    # -------------------------------------------------
                    if not added_ids:

                        print(
                            "[Batch Sync] All records already exist "
                            f"for school={safe_school}"
                        )

                        return {
                            "status": "already_exists",
                            "synced_ids": synced_ids,
                            "added_ids": [],
                            "already_exists_ids":
                                already_exists_ids,
                        }

                    # -------------------------------------------------
                    # Save ONE workbook after applying the whole batch.
                    # -------------------------------------------------
                    wb.save(
                        file_path
                    )

                    wb.close()
                    wb = None

                    with open(
                        file_path,
                        "r+b",
                    ) as file_handle:
                        os.fsync(
                            file_handle.fileno()
                        )

                    # -------------------------------------------------
                    # ONE upload for the whole school batch.
                    # -------------------------------------------------
                    client.upload_large_file(
                        local_path=file_path,
                        remote_folder=remote_folder,
                        remote_filename=remote_filename,
                        chunk_size_mb=10,
                        max_retries=4,
                    )

                    print(
                        "[Batch Sync] Upload successful. "
                        f"school={safe_school} "
                        f"records={len(synced_ids)} "
                        f"new={len(added_ids)} "
                        f"existing={len(already_exists_ids)}"
                    )

                    return {
                        "status": "uploaded",
                        "synced_ids": synced_ids,
                        "added_ids": added_ids,
                        "already_exists_ids":
                            already_exists_ids,
                    }

                # -----------------------------------------------------
                # Workbook changed while we were working.
                #
                # Discard everything local and rebuild the WHOLE batch
                # on top of the newest workbook.
                # -----------------------------------------------------
                except WorkbookConflictError as exc:

                    print(
                        "[Batch Sync Conflict] "
                        f"status={exc.status_code} "
                        f"school={safe_school} "
                        f"attempt="
                        f"{conflict_attempt}/"
                        f"{max_conflict_retries}"
                    )

                    if (
                        conflict_attempt
                        >= max_conflict_retries
                    ):
                        raise

                    wait = min(
                        2 ** (conflict_attempt - 1),
                        10,
                    )

                    print(
                        "[Batch Sync Conflict] "
                        "Discarding stale workbook. "
                        f"Retrying full batch after {wait}s."
                    )

                    time.sleep(wait)
                    continue

                except Exception as exc:

                    print(
                        "[Batch Sync Error] "
                        f"school={safe_school} "
                        f"error={exc}"
                    )

                    raise

                finally:

                    if wb is not None:
                        try:
                            wb.close()
                        except Exception:
                            pass

                    # Never reuse a local workbook.
                    try:

                        if os.path.exists(
                            file_path
                        ):

                            os.remove(
                                file_path
                            )

                            print(
                                "[CLEANUP] Batch temp file deleted: "
                                f"{file_path}"
                            )

                    except Exception as cleanup_error:

                        print(
                            "[CLEANUP WARNING] "
                            "Could not delete batch temp file: "
                            f"{cleanup_error}"
                        )

            raise RuntimeError(
                "Batch Excel synchronization failed "
                "after conflict retries."
            )