#!/usr/bin/env python3
"""Export one trusted DOCX through LibreOffice, then validate actual PDF pages."""
import argparse
from importlib.util import find_spec
import os
from pathlib import Path
import shutil
import subprocess
import sys
from xml.etree import ElementTree as ET


def font_config(directory, folders):
    root = ET.Element('fontconfig')
    for folder in folders:
        ET.SubElement(root, 'dir').text = str(folder)
    ET.SubElement(root, 'cachedir').text = str(directory / 'font-cache')
    alias = ET.SubElement(root, 'alias')
    ET.SubElement(alias, 'family').text = 'sans-serif'
    prefer = ET.SubElement(alias, 'prefer')
    for face in ['Arial', 'Hiragino Sans GB', 'Microsoft YaHei', 'Noto Sans CJK SC']:
        ET.SubElement(prefer, 'family').text = face
    path = directory / 'fonts.conf'
    ET.ElementTree(root).write(path, encoding='utf-8', xml_declaration=True)
    return {'FONTCONFIG_FILE': str(path), 'FONTCONFIG_PATH': str(directory)}


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument('docx', type=Path)
    cli.add_argument('outdir', type=Path, help='New, unused output directory')
    cli.add_argument('--pages', type=int, help='Expected physical page count')
    cli.add_argument('--font-dir', action='append', type=Path, default=[],
                     help='Use these font directories for the export process only')
    cli.add_argument('--soffice', help='Path to a compatible LibreOffice executable')
    args = cli.parse_args()
    source = args.docx.resolve()
    if not source.is_file() or source.suffix.lower() != '.docx':
        cli.error('Input must be a DOCX file.')
    exe = shutil.which(args.soffice) if args.soffice else shutil.which('soffice') or shutil.which('libreoffice')
    if not exe:
        cli.error('LibreOffice not found. Specify --soffice or export from Word.')
    if args.pages is not None and args.pages < 1:
        cli.error('Expected page count must be positive.')
    if any(find_spec(x) is None for x in ['pypdf', 'pdfplumber', 'pypdfium2']):
        cli.error('Install PDF dependencies from requirements.txt first.')
    directories = [p.expanduser().resolve() for p in args.font_dir]
    if any(not p.is_dir() for p in directories):
        cli.error('Check --font-dir. Supply an existing font directory.')
    if not directories and sys.platform == 'darwin':
        directories = [p for p in (Path('/System/Library/Fonts'), Path('/Library/Fonts'),
                                    Path.home() / 'Library/Fonts') if p.is_dir()]
    out = args.outdir.absolute()
    try:
        out.mkdir(parents=True, exist_ok=False)
    except FileExistsError:
        cli.error('Output already exists. Choose a new directory.')
    state = out / '.render'
    state.mkdir()
    env = os.environ.copy()
    if directories:
        env.update(font_config(state, directories))
    options = ('pdf:writer_pdf_Export:{"UseLosslessCompression":{"type":"boolean","value":"true"},'
               '"ReduceImageResolution":{"type":"boolean","value":"false"},'
               '"ExportBookmarks":{"type":"boolean","value":"true"}}')
    pdf = out / (source.stem + '.pdf')
    try:
        subprocess.run([exe, '-env:UserInstallation=' + (state / 'profile').as_uri(), '--headless',
                        '--convert-to', options, '--outdir', str(out), str(source)],
                       env=env, check=True, timeout=180)
    except (OSError, subprocess.SubprocessError) as exc:
        cli.error(str(exc))
    if not pdf.is_file() or not pdf.stat().st_size:
        cli.error('No PDF produced. Check the input file and LibreOffice installation.')
    here = Path(__file__).resolve().parent
    expected = ['--report-pages', str(args.pages)] if args.pages else []
    results = [subprocess.run([sys.executable, '-B', str(here / script), str(pdf), '--strict', *extra])
               for script, extra in [('audit.py', expected), ('check_print.py', [])]]
    if any(r.returncode for r in results):
        print('Export needs review. Inspect the diagnostics and the rendered file.', file=sys.stderr)
        return 1
    print('PDF ready for visual review:', pdf)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
