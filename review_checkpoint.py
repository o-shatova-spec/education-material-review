"""Збереження контрольних точок у Google Drive з резервом у сесії."""
import hashlib
import io
import json
import warnings

from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload, MediaIoBaseDownload
from googleapiclient.errors import HttpError
from google.auth.exceptions import GoogleAuthError

CHECKPOINT_FOLDER = '_checkpoints'
FOLDER_MIME = 'application/vnd.google-apps.folder'


def _drive(credentials):
    return build('drive', 'v3', credentials=credentials, cache_discovery=False)


def _escape(value):
    return str(value).replace('\\', '\\\\').replace("'", "\\'")


def _find_file(drive, parent_id, name):
    query = f"name = '{_escape(name)}' and '{_escape(parent_id)}' in parents and trashed = false"
    matches, token = [], None
    while True:
        response = drive.files().list(
            q=query, fields='files(id,name,mimeType),nextPageToken',
            pageSize=100, pageToken=token, supportsAllDrives=True,
            includeItemsFromAllDrives=True).execute(num_retries=3)
        matches.extend(x for x in response.get('files', []) if x['name'] == name)
        token = response.get('nextPageToken')
        if not token:
            break
    if len(matches) > 1:
        raise ValueError('Знайдено дублікати контрольної точки або папки.')
    return matches[0] if matches else None


def _checkpoint_folder(drive, root_id):
    existing = _find_file(drive, root_id, CHECKPOINT_FOLDER)
    if existing:
        if existing.get('mimeType') != FOLDER_MIME:
            raise ValueError('Назва папки контрольних точок зайнята файлом.')
        return existing['id']
    return drive.files().create(body={'name': CHECKPOINT_FOLDER,
        'mimeType': FOLDER_MIME, 'parents': [root_id]}, fields='id',
        supportsAllDrives=True).execute(num_retries=0)['id']


def _checkpoint_name(key):
    return 'review_' + hashlib.sha256(key.encode('utf-8')).hexdigest() + '.json'


def _session_slot(root_id, key):
    # Never share fallback data across users or Streamlit sessions.
    try:
        import streamlit as st
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        if get_script_run_ctx() is None:
            return None, None
        user = str(st.user.get('sub') or st.user.get('email') or '')
        if not user:
            return None, None
        slot = hashlib.sha256(json.dumps([user, root_id, key]).encode()).hexdigest()
        return st.session_state, '_review_checkpoint_' + slot
    except (ImportError, AttributeError, RuntimeError):
        return None, None


def _diagnostic(message):
    try:
        import streamlit as st
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        if get_script_run_ctx() is not None:
            notes = st.session_state.setdefault('review_checkpoint_diagnostics', [])
            if message not in notes:
                notes.append(message)
            return
    except (ImportError, AttributeError, RuntimeError):
        pass
    warnings.warn(message, RuntimeWarning, stacklevel=2)


_REMOTE_ERRORS = (HttpError, GoogleAuthError, OSError)


def save_checkpoint(credentials, root_id, key, review):
    """Return Drive file ID on remote success; None for session-only save."""
    if not isinstance(review, dict):
        raise ValueError('Контрольна точка має бути словником.')
    data = json.dumps(review, ensure_ascii=False, default=str).encode('utf-8')
    session, slot = _session_slot(root_id, key)
    if session is not None:
        session[slot] = {'data': data, 'pending': True}
    try:
        drive = _drive(credentials)
        folder_id = _checkpoint_folder(drive, root_id)
        filename = _checkpoint_name(key)
        media = MediaIoBaseUpload(io.BytesIO(data), mimetype='application/json', resumable=False)
        existing = _find_file(drive, folder_id, filename)
        if existing:
            result = drive.files().update(fileId=existing['id'], media_body=media,
                fields='id', supportsAllDrives=True).execute(num_retries=3)
        else:
            # Avoid automatic retries of non-idempotent create requests.
            result = drive.files().create(body={'name': filename, 'mimeType': 'application/json',
                'parents': [folder_id]}, media_body=media, fields='id',
                supportsAllDrives=True).execute(num_retries=0)
        if session is not None:
            session[slot]['pending'] = False
        return result['id']
    except _REMOTE_ERRORS as exc:
        if session is None:
            raise
        _diagnostic('Google Drive недоступний; контрольна точка лише в сесії: ' + type(exc).__name__)
        return None


def load_checkpoint(credentials, root_id, key):
    """Load pending local state first, otherwise prefer the remote checkpoint."""
    session, slot = _session_slot(root_id, key)
    local = session.get(slot) if session is not None else None
    if local and local['pending']:
        return json.loads(local['data'].decode('utf-8'))
    try:
        drive = _drive(credentials)
        folder = _find_file(drive, root_id, CHECKPOINT_FOLDER)
        if not folder:
            return None
        if folder.get('mimeType') != FOLDER_MIME:
            raise ValueError('Назва папки контрольних точок зайнята файлом.')
        existing = _find_file(drive, folder['id'], _checkpoint_name(key))
        if not existing:
            return None
        request = drive.files().get_media(fileId=existing['id'], supportsAllDrives=True)
        buffer = io.BytesIO()
        downloader = MediaIoBaseDownload(buffer, request)
        done = False
        while not done:
            _, done = downloader.next_chunk(num_retries=3)
        data = json.loads(buffer.getvalue().decode('utf-8'))
        if not isinstance(data, dict):
            raise ValueError('Некоректний формат контрольної точки.')
        if session is not None:
            session[slot] = {'data': buffer.getvalue(), 'pending': False}
        return data
    except _REMOTE_ERRORS as exc:
        _diagnostic('Не вдалося завантажити контрольну точку Drive: ' + type(exc).__name__)
        if local:
            return json.loads(local['data'].decode('utf-8'))
        raise
