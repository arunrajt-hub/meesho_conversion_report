"""
Shared Drive source utilities.
Fetch the latest matching file from a Google Drive Shared Drive folder.
Anyone can drop files there and run the script - no local path needed.

Default folder: https://drive.google.com/drive/folders/1ZpgFWg1c7eOZi1ZCSmmt-cURQj_jVcuc
Override via env: MEESHO_DRS_DRIVE_FOLDER_ID, RTO_PENDENCY_DRIVE_FOLDER_ID, or MEESHO_REPORTS_DRIVE_FOLDER_ID
"""

import fnmatch
import os
import tempfile
from pathlib import Path

try:
    from google.oauth2.service_account import Credentials
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseDownload
except ImportError:
    Credentials = None
    build = None
    MediaIoBaseDownload = None

SCOPES = ["https://www.googleapis.com/auth/drive.readonly"]

# Default Shared Drive folder - anyone can drop drs_report*.xlsx and lm*rto*pendency*dump* here
DEFAULT_DRIVE_FOLDER_ID = "1ZpgFWg1c7eOZi1ZCSmmt-cURQj_jVcuc"


def _get_drive_service(service_account_path: Path):
    """Build Drive API service with service account credentials."""
    if Credentials is None or build is None:
        raise ImportError("Install: pip install google-auth google-api-python-client")
    if not service_account_path.exists():
        return None
    creds = Credentials.from_service_account_file(str(service_account_path), scopes=SCOPES)
    return build("drive", "v3", credentials=creds)


def fetch_latest_file_from_drive(
    folder_id: str,
    pattern: str | list[str],
    service_account_path: Path,
    temp_dir: Path | None = None,
) -> Path | None:
    """
    List files in the Shared Drive folder, find latest matching pattern (by modifiedTime),
    download to temp file, return local Path. Returns None if no match or no folder_id.

    pattern: glob pattern or list of patterns e.g. "drs_report*.xlsx" or ["drs_report*.xlsx", "query_result*.xlsx"]
    """
    if not folder_id or not folder_id.strip():
        return None
    folder_id = folder_id.strip()

    service = _get_drive_service(service_account_path)
    if not service:
        return None

    try:
        # List files in folder - support Shared Drives
        # corpora='allDrives' allows access to Shared Drive folders
        results = (
            service.files()
            .list(
                q=f"'{folder_id}' in parents and trashed = false",
                spaces="drive",
                fields="files(id, name, modifiedTime, mimeType)",
                orderBy="modifiedTime desc",
                pageSize=50,
                corpora="allDrives",
                includeItemsFromAllDrives=True,
                supportsAllDrives=True,
            )
            .execute()
        )
        files = results.get("files", [])
        if not files:
            print("  [INFO] Drive folder is empty or not accessible (share folder with service account)")
            return None

        # Find latest match (support multiple patterns)
        patterns = [pattern] if isinstance(pattern, str) else pattern
        matched = None
        for f in files:
            name = f.get("name", "")
            for pat in patterns:
                if fnmatch.fnmatch(name.lower(), pat.lower()):
                    matched = f
                    break
            if matched:
                break

        if not matched:
            print(f"  [INFO] No file matching {patterns} in Drive folder (found: {[f.get('name') for f in files[:5]]}...)")
            return None

        file_id = matched["id"]
        file_name = matched.get("name", "downloaded_file")
        mime = matched.get("mimeType", "")

        # Download to temp file
        temp_dir = temp_dir or Path(tempfile.gettempdir())
        temp_dir.mkdir(parents=True, exist_ok=True)
        local_path = temp_dir / file_name

        if "vnd.google-apps.spreadsheet" in mime:
            # Native Google Sheet - must export to xlsx (export only supports Docs Editor files)
            data = (
                service.files()
                .export(fileId=file_id, mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                .execute()
            )
            local_path.write_bytes(data)
        else:
            # Uploaded file (xlsx, csv, etc.) - download directly via get_media
            import io

            request = service.files().get_media(fileId=file_id)
            fh = io.BytesIO()
            downloader = MediaIoBaseDownload(fh, request)
            done = False
            while not done:
                _, done = downloader.next_chunk()
            local_path.write_bytes(fh.getvalue())

        return local_path

    except Exception as e:
        print(f"  [WARN] Drive fetch failed: {e}")
        print("  [TIP] Share the folder with your service account (client_email from service_account_key.json) as Viewer")
        return None


def get_drive_folder_id(script_specific_var: str, generic_var: str = "MEESHO_REPORTS_DRIVE_FOLDER_ID") -> str | None:
    """Get folder ID from env: script-specific first, then generic, else default Shared Drive folder."""
    return (
        os.environ.get(script_specific_var)
        or os.environ.get(generic_var)
        or DEFAULT_DRIVE_FOLDER_ID
    )
