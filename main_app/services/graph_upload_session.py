import os
import time
from urllib.parse import quote

import requests


GRAPH_BASE = "https://graph.microsoft.com/v1.0"
_INVALID_SEGMENT_CHARS = set('\\/:*?"<>|')

# Errors that should trigger a FULL workbook re-download/rebuild
# in excel_utils.py, not a retry of the same stale local workbook.
_CONFLICT_STATUSES = {409, 412}

# Temporary service / throttling errors that may be retried safely.
_TRANSIENT_STATUSES = {
    423,  # Locked
    429,  # Too Many Requests
    500,
    502,
    503,
    504,
}


class WorkbookConflictError(RuntimeError):
    """
    Raised when the OneDrive workbook changed or conflicted
    after we downloaded it.

    The caller must:
        1. discard the local workbook,
        2. download the newest OneDrive copy,
        3. apply the row(s) again,
        4. retry the upload.
    """

    def __init__(self, status_code, message):
        self.status_code = status_code
        super().__init__(message)


class GraphUploadSessionClient:
    def __init__(self):
        self.tenant_id = os.getenv("AZURE_TENANT_ID")
        self.client_id = os.getenv("AZURE_CLIENT_ID")
        self.client_secret = os.getenv("AZURE_CLIENT_SECRET")
        self.user_email = os.getenv("ONEDRIVE_USER_EMAIL")
        self.root_folder = os.getenv(
            "ONEDRIVE_ROOT_FOLDER",
            "TIMSS",
        )

        missing = [
            key
            for key, value in {
                "AZURE_TENANT_ID": self.tenant_id,
                "AZURE_CLIENT_ID": self.client_id,
                "AZURE_CLIENT_SECRET": self.client_secret,
                "ONEDRIVE_USER_EMAIL": self.user_email,
            }.items()
            if not value
        ]

        if missing:
            raise RuntimeError(
                f"Missing env vars: {', '.join(missing)}"
            )

        self._token = None

        # Metadata captured BEFORE workbook download.
        # It belongs to this client instance / operation only.
        self._downloaded_item = None
        self._downloaded_remote_path = None

    # ---------------------------------------------------------
    # Authentication
    # ---------------------------------------------------------

    def get_app_token(self) -> str:
        token_url = (
            "https://login.microsoftonline.com/"
            f"{self.tenant_id}/oauth2/v2.0/token"
        )

        data = {
            "client_id": self.client_id,
            "client_secret": self.client_secret,
            "grant_type": "client_credentials",
            "scope": "https://graph.microsoft.com/.default",
        }

        response = requests.post(
            token_url,
            data=data,
            timeout=30,
        )

        response.raise_for_status()

        self._token = response.json()["access_token"]

        return self._token

    def _headers(self):
        if not self._token:
            self.get_app_token()

        return {
            "Authorization": f"Bearer {self._token}"
        }

    # ---------------------------------------------------------
    # Path validation
    # ---------------------------------------------------------

    @staticmethod
    def _validate_segment(
        segment: str,
        label: str,
    ) -> str:

        value = (segment or "").strip()

        if (
            not value
            or value in {".", ".."}
            or ".." in value
        ):
            raise ValueError(
                f"Unsafe {label}: {segment!r}"
            )

        if any(
            ch in value
            for ch in _INVALID_SEGMENT_CHARS
        ):
            raise ValueError(
                f"Invalid character in {label}: {segment!r}"
            )

        if (
            value.endswith(".")
            or value.endswith(" ")
        ):
            raise ValueError(
                f"Unsafe ending in {label}: {segment!r}"
            )

        return value

    def _build_remote_path(
        self,
        remote_folder: str,
        remote_filename: str,
    ) -> str:

        root_parts = [
            part
            for part in self.root_folder
            .replace("\\", "/")
            .split("/")
            if part
        ]

        if not root_parts:
            raise ValueError(
                "ONEDRIVE_ROOT_FOLDER is empty or invalid."
            )

        parts = []

        for index, part in enumerate(
            root_parts
        ):
            parts.append(
                self._validate_segment(
                    part,
                    f"root_folder segment {index + 1}",
                )
            )

        parts.append(
            self._validate_segment(
                remote_folder,
                "remote_folder",
            )
        )

        parts.append(
            self._validate_segment(
                remote_filename,
                "remote_filename",
            )
        )

        # Encode each path segment independently.
        return "/".join(
            quote(part, safe="")
            for part in parts
        )

    # ---------------------------------------------------------
    # Retry helpers
    # ---------------------------------------------------------

    @staticmethod
    def _retry_delay(
        response,
        attempt: int,
    ) -> int:

        retry_after = None

        if response is not None:
            retry_after = response.headers.get(
                "Retry-After"
            )

        if retry_after:
            try:
                return max(
                    1,
                    min(
                        int(retry_after),
                        60,
                    ),
                )
            except (
                TypeError,
                ValueError,
            ):
                pass

        # 2, 4, 8, 16...
        return min(
            2 ** attempt,
            30,
        )

    def _request_with_retry(
        self,
        method: str,
        url: str,
        *,
        headers=None,
        max_retries: int = 4,
        timeout=120,
        **kwargs,
    ):
        """
        Retry only temporary network/service failures.

        409 / 412 are intentionally NOT retried here because
        they require re-downloading the workbook.
        """

        last_exception = None

        for attempt in range(
            1,
            max_retries + 1,
        ):
            response = None

            try:
                response = requests.request(
                    method,
                    url,
                    headers=headers,
                    timeout=timeout,
                    **kwargs,
                )

                if (
                    response.status_code
                    in _TRANSIENT_STATUSES
                    and attempt < max_retries
                ):
                    wait = self._retry_delay(
                        response,
                        attempt,
                    )

                    print(
                        "[Graph] "
                        f"Transient {response.status_code}. "
                        f"Retry {attempt}/{max_retries} "
                        f"after {wait}s"
                    )

                    response.close()
                    time.sleep(wait)
                    continue

                return response

            except requests.RequestException as exc:
                last_exception = exc

                if attempt >= max_retries:
                    raise

                wait = min(
                    2 ** attempt,
                    30,
                )

                print(
                    "[Graph] Network error. "
                    f"Retry {attempt}/{max_retries} "
                    f"after {wait}s: {exc}"
                )

                time.sleep(wait)

        if last_exception:
            raise last_exception

        raise RuntimeError(
            "Graph request failed after retries."
        )

    # ---------------------------------------------------------
    # Workbook metadata
    # ---------------------------------------------------------

    def get_item_metadata(
        self,
        remote_folder: str,
        remote_filename: str,
    ):
        """
        Return metadata for an existing workbook.

        Returns:
            dict -> file exists
            None -> confirmed 404
        """

        remote_path = self._build_remote_path(
            remote_folder,
            remote_filename,
        )

        user = quote(
            self.user_email,
            safe="@",
        )

        url = (
            f"{GRAPH_BASE}/users/{user}"
            f"/drive/root:/{remote_path}"
        )

        response = self._request_with_retry(
            "GET",
            url,
            headers=self._headers(),
            timeout=60,
        )

        if response.status_code == 404:
            return None

        response.raise_for_status()

        data = response.json()

        return {
            "id": data.get("id"),
            "eTag": data.get("eTag"),
            "name": data.get("name"),
            "size": data.get("size"),
        }

    # ---------------------------------------------------------
    # Download
    # ---------------------------------------------------------

    def download_file(
        self,
        remote_folder: str,
        remote_filename: str,
        local_path: str,
    ) -> bool:
        """
        Safely download the CURRENT workbook.

        Before downloading, capture:
            item ID
            eTag

        These values are later used when creating the upload
        session so we cannot silently overwrite a newer file.

        Returns:
            True  -> existing workbook downloaded
            False -> confirmed 404

        Any other failure is raised.
        """

        # Clear old operation state.
        self._downloaded_item = None
        self._downloaded_remote_path = None

        remote_path = self._build_remote_path(
            remote_folder,
            remote_filename,
        )

        metadata = self.get_item_metadata(
            remote_folder,
            remote_filename,
        )

        if metadata is None:
            # Confirmed 404.
            return False

        item_id = metadata.get("id")

        if not item_id:
            raise RuntimeError(
                "OneDrive workbook metadata "
                "did not contain an item ID."
            )

        user = quote(
            self.user_email,
            safe="@",
        )

        # Download by immutable item ID rather than path.
        url = (
            f"{GRAPH_BASE}/users/{user}"
            f"/drive/items/{quote(item_id, safe='')}"
            "/content"
        )

        response = self._request_with_retry(
            "GET",
            url,
            headers=self._headers(),
            timeout=120,
            stream=True,
        )

        response.raise_for_status()

        os.makedirs(
            os.path.dirname(local_path),
            exist_ok=True,
        )

        with open(
            local_path,
            "wb",
        ) as file_handle:

            for chunk in response.iter_content(
                chunk_size=1024 * 1024
            ):
                if chunk:
                    file_handle.write(chunk)

        response.close()

        # IMPORTANT:
        # Store the metadata from BEFORE download.
        self._downloaded_item = metadata
        self._downloaded_remote_path = remote_path

        return True

    # ---------------------------------------------------------
    # Upload session
    # ---------------------------------------------------------

    def create_upload_session(
        self,
        remote_path: str,
    ) -> str:
        """
        Create an upload session.

        Existing workbook:
            - update by item ID
            - protect with If-Match = original eTag

        New workbook:
            - create by path
            - conflict behavior = fail

        A 409/412 is returned to excel_utils so the WHOLE
        download -> modify -> upload cycle can restart.
        """

        user = quote(
            self.user_email,
            safe="@",
        )

        existing_item = None

        if (
            self._downloaded_item
            and self._downloaded_remote_path
            == remote_path
        ):
            existing_item = (
                self._downloaded_item
            )

        # -----------------------------------------------------
        # Existing workbook
        # -----------------------------------------------------
        if existing_item:

            item_id = existing_item.get("id")
            etag = existing_item.get("eTag")

            if not item_id:
                raise RuntimeError(
                    "Existing workbook has no item ID."
                )

            url = (
                f"{GRAPH_BASE}/users/{user}"
                f"/drive/items/"
                f"{quote(item_id, safe='')}"
                "/createUploadSession"
            )

            headers = {
                **self._headers(),
                "Content-Type": "application/json",
            }

            if etag:
                headers["If-Match"] = etag

            response = self._request_with_retry(
                "POST",
                url,
                headers=headers,
                json={},
                timeout=60,
            )

        # -----------------------------------------------------
        # New workbook after confirmed 404
        # -----------------------------------------------------
        else:

            url = (
                f"{GRAPH_BASE}/users/{user}"
                f"/drive/root:/{remote_path}"
                ":/createUploadSession"
            )

            payload = {
                "item": {
                    "@microsoft.graph.conflictBehavior":
                        "fail"
                }
            }

            response = self._request_with_retry(
                "POST",
                url,
                headers={
                    **self._headers(),
                    "Content-Type":
                        "application/json",
                },
                json=payload,
                timeout=60,
            )

        # -----------------------------------------------------
        # Conflict / stale workbook
        # -----------------------------------------------------
        if response.status_code in _CONFLICT_STATUSES:

            message = (
                f"{response.status_code} "
                "OneDrive workbook conflict."
            )

            raise WorkbookConflictError(
                response.status_code,
                message,
            )

        response.raise_for_status()

        data = response.json()

        upload_url = data.get(
            "uploadUrl"
        )

        if not upload_url:
            raise RuntimeError(
                "Graph did not return uploadUrl."
            )

        return upload_url

    # ---------------------------------------------------------
    # Chunked upload
    # ---------------------------------------------------------

    def upload_large_file(
        self,
        local_path: str,
        remote_folder: str,
        remote_filename: str,
        chunk_size_mb: int = 10,
        max_retries: int = 4,
    ) -> dict:
        """
        Chunked upload.

        IMPORTANT:
        409 / 412 are NOT retried using the same local workbook.
        They are raised so excel_utils can re-download the newest
        workbook and rebuild the changes.

        Temporary 423 / 429 / 5xx / network failures may retry.
        """

        chunk_size = (
            chunk_size_mb
            * 1024
            * 1024
        )

        # Microsoft recommends fragment sizes that are a
        # multiple of 320 KiB.
        fragment_unit = 320 * 1024

        if chunk_size % fragment_unit != 0:
            raise ValueError(
                "chunk_size must be a multiple "
                "of 320 KiB."
            )

        remote_path = self._build_remote_path(
            remote_folder,
            remote_filename,
        )

        total_size = os.path.getsize(
            local_path
        )

        for attempt in range(
            1,
            max_retries + 1,
        ):
            try:

                upload_url = (
                    self.create_upload_session(
                        remote_path
                    )
                )

                start = 0

                with open(
                    local_path,
                    "rb",
                ) as file_handle:

                    while start < total_size:

                        end = min(
                            start + chunk_size,
                            total_size,
                        ) - 1

                        length = (
                            end - start
                        ) + 1

                        file_handle.seek(start)

                        chunk = file_handle.read(
                            length
                        )

                        headers = {
                            "Content-Length":
                                str(length),
                            "Content-Range":
                                (
                                    f"bytes "
                                    f"{start}-{end}/"
                                    f"{total_size}"
                                ),
                        }

                        # Upload URL is pre-authenticated.
                        # Do NOT add Graph Authorization header.
                        response = requests.put(
                            upload_url,
                            headers=headers,
                            data=chunk,
                            timeout=180,
                        )

                        if response.status_code in (
                            200,
                            201,
                        ):
                            return response.json()

                        if response.status_code == 202:
                            start = end + 1
                            continue

                        if (
                            response.status_code
                            in _CONFLICT_STATUSES
                        ):
                            raise WorkbookConflictError(
                                response.status_code,
                                (
                                    f"{response.status_code} "
                                    "OneDrive workbook conflict."
                                ),
                            )

                        if (
                            response.status_code
                            in _TRANSIENT_STATUSES
                        ):
                            raise requests.HTTPError(
                                (
                                    f"{response.status_code} "
                                    f"{response.text}"
                                ),
                                response=response,
                            )

                        response.raise_for_status()

                raise RuntimeError(
                    "Upload loop finished without "
                    "completion response."
                )

            except WorkbookConflictError:
                # Never retry stale content here.
                raise

            except requests.HTTPError as exc:

                status_code = getattr(
                    exc.response,
                    "status_code",
                    None,
                )

                if (
                    status_code
                    in _TRANSIENT_STATUSES
                    and attempt < max_retries
                ):
                    wait = self._retry_delay(
                        exc.response,
                        attempt,
                    )

                    print(
                        "[OneDrive Upload] "
                        f"Transient {status_code}. "
                        f"Retry {attempt}/{max_retries} "
                        f"after {wait}s"
                    )

                    time.sleep(wait)
                    continue

                raise

            except requests.RequestException as exc:

                if attempt < max_retries:

                    wait = min(
                        2 ** attempt,
                        30,
                    )

                    print(
                        "[OneDrive Upload] "
                        "Network error. "
                        f"Retry {attempt}/"
                        f"{max_retries} "
                        f"after {wait}s: {exc}"
                    )

                    time.sleep(wait)
                    continue

                raise

        raise RuntimeError(
            "Upload failed after max retries."
        )