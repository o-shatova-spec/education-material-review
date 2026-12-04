
"""Збереження проміжних результатів експертизи в Google Drive."""

import hashlib
import io
import json

from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload, MediaIoBaseDownload


CHECKPOINT_FOLDER = "_checkpoints"


def _drive(credentials):
    return build(
        "drive", "v3",
        credentials=credentials,
        cache_discovery=False
    )


def _find_file(drive, parent_id, name):
    safe_name = name.replace("\\", "\\\\").replace("'", "\\'")
    query = (
        f"name = '{safe_name}' "
        f"and '{parent_id}' in parents "
        "and trashed = false"
    )
   
    response = drive.files().list(
        q=query,
        fields="files(id,name,mimeType),nextPageToken",
        pageSize=100,
        supportsAllDrives=True,
        includeItemsFromAllDrives=True
    ).execute()

    return next(
        (item for item in response.get("files", [])
         if item["name"] == name),
        None
    )


def _checkpoint_folder(drive, root_id):
    existing = _find_file(drive, root_id, CHECKPOINT_FOLDER)

    if existing:
        if existing.get("mimeType") != "application/vnd.google-apps.folder":
            raise ValueError("Назва папки контрольних точок зайнята файлом.")
        return existing["id"]

    created = drive.files().create(
        body={
            "name": CHECKPOINT_FOLDER,
            "mimeType": "application/vnd.google-apps.folder",
            "parents": [root_id]
        },
        fields="id",
        supportsAllDrives=True
    ).execute()

    return created["id"]


def _checkpoint_name(key):
    digest = hashlib.sha256(key.encode("utf-8")).hexdigest()
    return f"review_{digest}.json"


def save_checkpoint(credentials, root_id, key, review):
    """Створити або оновити контрольну точку документа."""

    drive = _drive(credentials)
    folder_id = _checkpoint_folder(drive, root_id)
    filename = _checkpoint_name(key)

    data = json.dumps(
        review, ensure_ascii=False, default=str
    ).encode("utf-8")

    media = MediaIoBaseUpload(
        io.BytesIO(data),
        mimetype="application/json",
        resumable=False
    )

    existing = _find_file(drive, folder_id, filename)

    if existing:
        result = drive.files().update(
            fileId=existing["id"],
            media_body=media,
            fields="id",
            supportsAllDrives=True
        ).execute()
    else:
        result = drive.files().create(
            body={
                "name": filename,
                "mimeType": "application/json",
                "parents": [folder_id]
            },
            media_body=media,
            fields="id",
            supportsAllDrives=True
        ).execute()

    return result["id"]


def load_checkpoint(credentials, root_id, key):
    """Завантажити раніше збережений стан документа."""

    drive = _drive(credentials)
    folder = _find_file(drive, root_id, CHECKPOINT_FOLDER)

    if not folder:
        return None

    existing = _find_file(
        drive, folder["id"], _checkpoint_name(key)
    )

    if not existing:
        return None

    request = drive.files().get_media(
        fileId=existing["id"],
        supportsAllDrives=True
    )

    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)

    done = False
    while not done:
        _, done = downloader.next_chunk()

    data = json.loads(buffer.getvalue().decode("utf-8"))

    if not isinstance(data, dict):
        raise ValueError("Некоректний формат контрольної точки.")

    return data
