"""Індексація PDF, DOCX, PPTX у звичайних і вкладених ZIP-архівах.

Файли хешуються потоком. Для вкладених ZIP використовуються приватні
тимчасові файли, які видаляються, коли індекс більше не використовується.
Назви папок та вкладених архівів зберігаються у віртуальному шляху.
Модуль не викликає ШІ і не завантажує матеріали в сторонні сервіси.
"""

from __future__ import annotations

import hashlib
import lzma
import tempfile
import zlib
from dataclasses import dataclass, field
from pathlib import Path
from zipfile import BadZipFile, ZipFile, ZipInfo

MAX_ARCHIVE_BYTES = 500 * 1024**2
MAX_DOCUMENT_BYTES = 100 * 1024**2
MAX_EXPANDED_BYTES = 5 * 1024**3
MAX_COMPRESSION_RATIO = 1000
MAX_NESTED_DEPTH = 8  # Додаткові рівні після зовнішнього ZIP.
READ_SIZE = 1024**2
EXTENSIONS = ('.pdf', '.docx', '.pptx')
_READ_ERRORS = (OSError, BadZipFile, RuntimeError, ValueError,
                NotImplementedError, EOFError, zlib.error, lzma.LZMAError)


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


def _safe_path(name):
    name = str(name).replace('\\', '/')
    parts = name.split('/')
    if (name.startswith('/') or '..' in parts or '\x00' in name
            or any(p.startswith('._') or p in ('__MACOSX', '.DS_Store') for p in parts)
            or (parts and ':' in parts[0])):
        return None
    parts = [part for part in parts if part not in ('', '.')]
    return '/'.join(parts) if parts else None


def _safe_name(name):
    name = _safe_path(name)
    return name if name and name.lower().endswith(EXTENSIONS) else None


@dataclass(frozen=True)
class MaterialFile:
    name: str
    size: int
    sha256: str
    source: object
    member: ZipInfo | None = None
    # Спільний власник тимчасових файлів; вони живуть стільки, скільки індекс.
    _temporary: object = field(default=None, repr=False, compare=False)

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


class _ExpandedLimit(ValueError):
    pass


class _ZipScanner:
    def __init__(self, inventory=None):
        self.inventory = inventory
        self.files = []
        self.issues = []
        self.expanded = 0
        self.temporary = None
        self.serial = 0

    def _reserve(self, size):
        # Загальний бюджет для документів і вкладених ZIP на всіх рівнях.
        # Ураховуємо також байти контейнерів, а не тільки кінцевих документів.
        self.expanded += size
        if self.expanded > MAX_EXPANDED_BYTES:
            raise _ExpandedLimit(
                'Сумарний розпакований обсяг документів і вкладених ZIP '
                'перевищує 5 ГіБ — архів не перевірено.'
            )

    def _extract_nested(self, archive, entry):
        if self.temporary is None:
            self.temporary = tempfile.TemporaryDirectory(prefix='material-review-')
        self.serial += 1
        path = Path(self.temporary.name) / f'{self.serial}.zip'
        total = 0
        try:
            # Ім'я з архіву не використовується як локальний шлях.
            with archive.open(entry) as stream, path.open('xb') as out:
                while True:
                    chunk = stream.read(READ_SIZE)
                    if not chunk:
                        break
                    total += len(chunk)
                    if total > entry.file_size or total > MAX_ARCHIVE_BYTES:
                        raise ValueError('Вкладений ZIP перевищує заявлений або дозволений розмір.')
                    out.write(chunk)
            if total != entry.file_size:
                raise ValueError('Фактичний розмір вкладеного ZIP не збігається з очікуваним.')
            return path
        except BaseException:
            path.unlink(missing_ok=True)
            raise

    def walk(self, source, prefix='', depth=0):
        """Обійти архів; окремі помилки не блокують решту документів."""
        with ZipFile(source) as archive:
            for entry in archive.infolist():
                if entry.is_dir():
                    continue
                name = _safe_path(entry.filename)
                if name is None:
                    # Не обробляємо приховані системні файли та небезпечні шляхи.
                    continue
                lower = name.lower()
                nested = lower.endswith('.zip')
                full_name = f'{prefix}/{name}' if prefix else name
                if not nested and not lower.endswith(EXTENSIONS):
                    if self.inventory is not None:
                        self.inventory.append({'name': full_name, 'size': entry.file_size})
                    continue
                limit = MAX_ARCHIVE_BYTES if nested else MAX_DOCUMENT_BYTES
                if not 0 < entry.file_size <= limit:
                    self.issues.append(
                        f'{full_name}: порожній файл або понад '
                        f'{500 if nested else 100} МБ — не перевірено.'
                    )
                    continue
                if entry.flag_bits & 1:
                    self.issues.append(f'{full_name}: файл захищений паролем — не перевірено.')
                    continue
                if entry.file_size > MAX_COMPRESSION_RATIO * max(entry.compress_size, 1):
                    self.issues.append(f'{full_name}: аномальний коефіцієнт стиснення — не перевірено.')
                    continue
                if nested and depth >= MAX_NESTED_DEPTH:
                    self.issues.append(
                        f'{full_name}: перевищено {MAX_NESTED_DEPTH} рівнів вкладених ZIP — не перевірено.'
                    )
                    continue
                self._reserve(entry.file_size)
                try:
                    if nested:
                        path = self._extract_nested(archive, entry)
                        begin = len(self.files)
                        try:
                            # Наприклад Урок 16.zip -> Урок 16/Конспект.docx:
                            # чинний визначник номера уроку бачить звичайну папку.
                            self.walk(path, full_name[:-4], depth + 1)
                        finally:
                            # Якщо цей контейнер не містить прямих документів,
                            # його байти більше не потрібні; дочірні ZIP незалежні.
                            if not any(item.source == path for item in self.files[begin:]):
                                path.unlink(missing_ok=True)
                    else:
                        # Хеш відповідає реальним байтам документа, незалежно
                        # від того, на якому рівні архіву він знаходиться.
                        with archive.open(entry) as stream:
                            digest = _stream_hash(stream, entry.file_size)
                        self.files.append(MaterialFile(
                            full_name, entry.file_size, digest, source, entry,
                            self.temporary if depth else None,
                        ))
                except _ExpandedLimit:
                    raise
                except _READ_ERRORS as exc:
                    kind = 'вкладений ZIP' if nested else 'документ'
                    self.issues.append(f'{full_name}: не вдалося прочитати {kind}: {exc}')

    def cleanup(self):
        self.files.clear()
        if self.temporary is not None:
            self.temporary.cleanup()
            self.temporary = None


def scan_documents(mode, uploads, *, inventory=None):
    """Повернути (список MaterialFile, список попереджень).

    Сумісно з попередньою версією app.py та tot_tz_review.py.
    Зовнішній і вкладені ZIP — до 500 МБ кожний; документ — до 100 МБ.
    Вкладені ZIP опрацьовуються автоматично до восьми рівнів.
    """
    files, issues = [], []
    if mode == 'ZIP-архів':
        if uploads is None:
            return files, issues
        scanner = _ZipScanner(inventory=inventory)
        try:
            if _stream_size(uploads) > MAX_ARCHIVE_BYTES:
                return files, ['ZIP перевищує ліміт 500 МБ.']
            original = uploads.tell()
            try:
                scanner.walk(uploads)
            finally:
                uploads.seek(original)
        except _ExpandedLimit as exc:
            scanner.cleanup()
            return [], scanner.issues + [str(exc)]
        except _READ_ERRORS as exc:
            scanner.cleanup()
            return [], scanner.issues + [f'Не вдалося відкрити ZIP: {exc}']
        # При відсутності вкладених документів тимчасові дані не потрібні.
        if scanner.temporary is not None and not any(
                item._temporary is not None for item in scanner.files):
            scanner.temporary.cleanup()
        return scanner.files, scanner.issues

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
        except _READ_ERRORS as exc:
            issues.append(f'{name}: не вдалося прочитати документ: {exc}')
    return files, issues


# Тримати індекс тільки у сесії конкретного користувача. Не використовувати
# st.cache_resource/data для матеріалів: це глобальні кеші сервера.
def upload_fingerprint(mode, uploads):
    """SHA-256 усіх завантажень без копіювання ZIP у пам'ять."""
    sources = [uploads] if mode == 'ZIP-архів' and uploads is not None else (uploads or [])
    items = []
    for source in sources:
        try:
            view = source.getbuffer()
        except AttributeError:
            original = source.tell()
            try:
                source.seek(0)
                digest = hashlib.sha256()
                while True:
                    chunk = source.read(READ_SIZE)
                    if not chunk:
                        break
                    digest.update(chunk)
                value = digest.digest()
            finally:
                source.seek(original)
        else:
            try:
                value = hashlib.sha256(view).digest()
            finally:
                view.release()
        items.append((str(getattr(source, 'name', '')), value))
    return tuple(items)


def scan_documents_cached(mode, uploads, session, *, slot='main', fingerprint=None):
    """Повторне читання того самого архіву використовує готовий індекс.

    Допускаємо тільки один поточний архів на слот (головний / масовий облік).
    Новий вміст або назва примусово викликають нову перевірку.
    """
    cache = session.setdefault('_material_upload_index_v2', {})
    identity = (mode, upload_fingerprint(mode, uploads) if fingerprint is None else fingerprint)
    saved = cache.get(slot)
    if saved is not None and saved[0] == identity:
        return list(saved[1]), list(saved[2])
    # Звільняємо попередні вкладені тимчасові архіви, якщо більше не використовуються.
    cache.pop(slot, None)
    extra = []
    files, warnings = scan_documents(mode, uploads, inventory=extra)
    cache[slot] = (identity, tuple(files), tuple(warnings), tuple(extra))
    return list(files), list(warnings)


def cached_archive_inventory(mode, uploads, session, *, slot='main', fingerprint=None):
    """Облік інших файлів усіх рівнів ZIP без повторного розпакування."""
    if mode != 'ZIP-архів' or uploads is None:
        return []
    scan_documents_cached(mode, uploads, session, slot=slot, fingerprint=fingerprint)
    return [dict(item) for item in session['_material_upload_index_v2'][slot][3]]
