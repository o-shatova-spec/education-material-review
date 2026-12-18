"""Доступ до навчальних матеріалів без розпакування всього ZIP у пам'ять.

Індексація та SHA-256 відбуваються потоком; байти окремого документа
зчитуються лише коли конкретний модуль обробляє саме цей документ.
Не розпаковує файли на диск і не зберігає дані між сесіями.
"""

from __future__ import annotations

import hashlib
from dataclasses import dataclass
from zipfile import BadZipFile, ZipFile, ZipInfo

MAX_ARCHIVE_BYTES = 500 * 1024**2
MAX_DOCUMENT_BYTES = 100 * 1024**2
# Захист від надмірного розпакування незалежно від кількості документів.
MAX_EXPANDED_BYTES = 5 * 1024**3
MAX_COMPRESSION_RATIO = 1000
READ_SIZE = 1024**2
EXTENSIONS = ('.pdf', '.docx', '.pptx')


def _stream_size(source):
    position = source.tell()
    try:
        source.seek(0, 2)
        return source.tell()
    finally:
        source.seek(position)


def _stream_hash(stream, expected_size):
    digest = hashlib.sha256()
    total = 0
    while True:
        chunk = stream.read(READ_SIZE)
        if not chunk:
            break
        total += len(chunk)
        if total > MAX_DOCUMENT_BYTES or total > expected_size:
            raise ValueError('Фактичний розмір перевищує дозволений.')
        digest.update(chunk)
    if total != expected_size:
        raise ValueError('Фактичний розмір не збігається з очікуваним.')
    return digest.hexdigest()


def _safe_name(name):
    name = str(name).replace('\\', '/')
    parts = name.split('/')
    if (name.startswith('/') or '..' in parts
            or any(p.startswith('._') or p in ('__MACOSX', '.DS_Store') for p in parts)
            or (parts and ':' in parts[0])):
        return None
    return name if name.lower().endswith(EXTENSIONS) else None


@dataclass(frozen=True)
class MaterialFile:
    name: str
    size: int
    sha256: str
    source: object
    member: ZipInfo | None = None

    def getvalue(self) -> bytes:
        """Інтерфейс сумісний з UploadedFile: читає лише цей документ."""
        if self.member is None:
            original = self.source.tell()
            try:
                self.source.seek(0)
                data = self.source.read(self.size + 1)
            finally:
                self.source.seek(original)
        else:
            with ZipFile(self.source) as archive:
                with archive.open(self.member) as stream:
                    data = stream.read(self.size + 1)
        if len(data) != self.size or len(data) > MAX_DOCUMENT_BYTES:
            raise ValueError(f'{self.name}: фактичний розмір змінився.')
        return data


def scan_documents(mode, uploads):
    """Повернути індекс усіх доступних документів та окремі повідомлення.

    Немає довільного ліміту на кількість документів. Ліміти 500 МБ ZIP,
    100 МБ документа і 5 ГіБ сумарного розпакованого обсягу залишаються
    захистом ресурсу сервера. Виняткові файли не позначаються перевіреними.
    """
    files, issues = [], []
    if mode == 'ZIP-архів':
        if uploads is None:
            return files, issues
        if _stream_size(uploads) > MAX_ARCHIVE_BYTES:
            return files, ['ZIP перевищує ліміт 500 МБ.']
        try:
            with ZipFile(uploads) as archive:
                members = [(entry, _safe_name(entry.filename))
                           for entry in archive.infolist() if not entry.is_dir()]
                selected = []
                expanded = 0
                for entry, name in members:
                    if name is None:
                        continue
                    if not 0 < entry.file_size <= MAX_DOCUMENT_BYTES:
                        issues.append(f'{name}: порожній файл або понад 100 МБ — не перевірено.')
                        continue
                    if entry.file_size > MAX_COMPRESSION_RATIO * max(entry.compress_size, 1):
                        issues.append(f'{name}: аномальний коефіцієнт стиснення — не перевірено.')
                        continue
                    expanded += entry.file_size
                    if expanded > MAX_EXPANDED_BYTES:
                        return [], issues + ['Розпакований обсяг перевищує 5 ГіБ — архів не перевірено.']
                    selected.append((entry, name))
                for entry, name in selected:
                    try:
                        with archive.open(entry) as stream:
                            digest = _stream_hash(stream, entry.file_size)
                        files.append(MaterialFile(name, entry.file_size, digest, uploads, entry))
                    except (OSError, BadZipFile, RuntimeError, ValueError, NotImplementedError) as exc:
                        issues.append(f'{name}: не вдалося прочитати документ: {exc}')
        except (OSError, BadZipFile, RuntimeError, ValueError, NotImplementedError) as exc:
            return [], issues + [f'Не вдалося відкрити ZIP: {exc}']
    else:
        for uploaded in uploads or []:
            name = _safe_name(uploaded.name)
            if name is None:
                continue
            try:
                size = _stream_size(uploaded)
                if not 0 < size <= MAX_DOCUMENT_BYTES:
                    issues.append(f'{name}: порожній файл або понад 100 МБ — не перевірено.')
                    continue
                original = uploaded.tell()
                try:
                    uploaded.seek(0)
                    digest = _stream_hash(uploaded, size)
                finally:
                    uploaded.seek(original)
                files.append(MaterialFile(name, size, digest, uploaded))
            except (OSError, ValueError) as exc:
                issues.append(f'{name}: не вдалося прочитати документ: {exc}')
    return files, issues
