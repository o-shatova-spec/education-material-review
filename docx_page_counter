"""Підрахунок сторінок DOCX після локального відтворення в PDF (без ШІ)."""
from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
from pathlib import Path

import pymupdf


def count_docx_pages(data: bytes) -> dict:
    """Кількість сторінок у PDF, створеному локальним LibreOffice.

    Кількість може відрізнятися від Microsoft Word через шрифти/верстку.
    Не робимо припущень, коли конвертування недоступне.
    """
    office = shutil.which('libreoffice') or shutil.which('soffice')
    if not office:
        return {
            'count': None, 'unit': 'сторінки', 'format': 'DOCX',
            'method': 'LibreOffice не встановлено на сервері',
            'note': 'Налаштуйте packages.txt та перезапустіть застосунок.',
        }

    if not data:
        raise ValueError('Порожній DOCX.')

    with tempfile.TemporaryDirectory(prefix='docx-pages-') as temp:
        directory = Path(temp)
        source = directory / 'input.docx'
        source.write_bytes(data)
        outdir = directory / 'converted'
        outdir.mkdir()
        profile = (directory / 'lo-profile').as_uri()
        cmd = [
            office, f'-env:UserInstallation={profile}', '--headless',
            '--convert-to', 'pdf:writer_pdf_Export',
            '--outdir', str(outdir), str(source),
        ]
        try:
            result = subprocess.run(
                cmd, capture_output=True, text=True, timeout=90,
                check=False, env={**{k: v for k, v in os.environ.items() if k != 'DISPLAY'}, 'SAL_USE_VCLPLUGIN': 'svp'},
            )
        except subprocess.TimeoutExpired:
            return {
                'count': None, 'unit': 'сторінки', 'format': 'DOCX',
                'method': 'Не завершено конвертування DOCX за 90 секунд',
                'note': 'Потрібно перевірити або спростити файл.',
            }
        pdf = outdir / 'input.pdf'
        if result.returncode != 0 or not pdf.is_file():
            reason = (result.stderr or result.stdout or 'PDF не створено').strip()
            return {
                'count': None, 'unit': 'сторінки', 'format': 'DOCX',
                'method': 'Помилка локального перетворення DOCX',
                'note': reason[:250],
            }
        with pymupdf.open(str(pdf)) as document:
            return {
                'count': len(document), 'unit': 'сторінки',
                'format': 'DOCX',
                'method': 'DOCX → PDF (LibreOffice, серверна верстка)',
                'note': 'Кількість сторінок визначено за PDF, '
                        'створеним LibreOffice; у Microsoft Word вона може відрізнятися.',
            }


def count_document_extent(filename: str, content: bytes, default_counter):
    if filename.lower().endswith('.docx'):
        return count_docx_pages(content)
    return default_counter(filename, content)
