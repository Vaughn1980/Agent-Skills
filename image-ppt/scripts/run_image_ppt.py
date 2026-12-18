#!/usr/bin/env python3
"""Local SVG-to-PPT backend and current-conversation vision handoff. No inference API."""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent
from host_selection import HOSTS, choice_request


def run_python(name: str, *arguments: str) -> dict:
    environment = os.environ.copy()
    environment['PYTHONIOENCODING'] = 'utf-8'
    process = subprocess.run([sys.executable, str(SCRIPTS / name), *map(str, arguments)],
                             text=True, encoding='utf-8', capture_output=True, env=environment)
    if process.returncode:
        raise RuntimeError(f'{name} failed: {(process.stderr or process.stdout).strip()[-4000:]}')
    try:
        item = json.loads(process.stdout)
        if isinstance(item, dict):
            return item
    except json.JSONDecodeError:
        pass
    for line in reversed(process.stdout.splitlines()):
        try:
            item = json.loads(line)
            if isinstance(item, dict):
                return item
        except json.JSONDecodeError:
            pass
    return {'completed': True}


def get_job(root: Path, name: str | None) -> tuple[str, Path]:
    root.mkdir(parents=True, exist_ok=True)
    if name is not None:
        if not re.fullmatch(r'image_ppt_[1-9][0-9]*', name):
            raise ValueError('job-name must be image_ppt_N with a positive integer N')
        path = root / name
        path.mkdir(exist_ok=True)
        return name, path
    number = 1
    while True:
        candidate = f'image_ppt_{number}'
        try:
            path = root / candidate
            path.mkdir()
            return candidate, path
        except FileExistsError:
            number += 1


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open('rb') as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(block)
    return digest.hexdigest()


def copy_distinct(source: Path, target: Path) -> None:
    if source.resolve() != target.resolve():
        shutil.copyfile(source, target)


def execute(args: argparse.Namespace) -> dict:
    if args.application == 'ppt' and args.mode == 'live' and not args.host_application:
        if args.job_name and re.fullmatch(r'image_ppt_[1-9][0-9]*',args.job_name):
            prior_path=args.output_root.expanduser().resolve()/args.job_name/'recognition-request.json'
            if prior_path.is_file():
                prior_host=json.loads(prior_path.read_text(encoding='utf-8')).get('host_application')
                if prior_host in HOSTS:
                    args.host_application=prior_host
        if not args.host_application:
            return choice_request()
    root = args.output_root.expanduser().resolve()
    name, job = get_job(root, args.job_name)
    image = args.input_image.expanduser().resolve() if args.input_image else None
    svg = args.input_svg or args.recognized_svg
    request_file = job / 'recognition-request.json'
    provenance = {'skill': 'image-ppt', 'recognition_provider': 'current-codex-agent',
                  'external_recognition_api': False, 'job_name': name,'host_application':args.host_application}
    if image:
        if not image.is_file():
            raise FileNotFoundError(image)
        from PIL import Image
        with Image.open(image) as picture:
            dimensions = {'width': picture.width, 'height': picture.height}
        provenance.update(input_image=str(image), input_sha256=sha256(image), source_canvas=dimensions)
        if request_file.is_file():
            prior = json.loads(request_file.read_text(encoding='utf-8'))
            if prior.get('input_sha256') and prior['input_sha256'] != provenance['input_sha256']:
                raise ValueError('This job belongs to a different source image; start a new job')
    if svg is None:
        provenance.update(status='needs_codex_vision', ok=False,
                          instruction='The current conversation agent must view the source image, author a local SVG with live text, and resume with --recognized-svg and this --job-name. No script has performed recognition or created a PPTX.')
        request_file.write_text(json.dumps(provenance, ensure_ascii=False, indent=2), encoding='utf-8')
        return dict(provenance, request_file=str(request_file))

    svg = svg.expanduser().resolve()
    if not svg.is_file():
        raise FileNotFoundError(svg)
    output = job / (name + ('.pptx' if args.application == 'ppt' else '.ai'))
    if output.exists():
        raise FileExistsError(f'Output exists; use a new job: {output}')
    if args.input_pptx and args.input_pptx.resolve() == output.resolve():
        raise ValueError('The source deck cannot be overwritten')
    if args.application == 'ai' and (args.input_pptx or args.slide_index):
        raise ValueError('input-pptx and slide-index only apply to PowerPoint')

    raw_svg = job / 'recognized.svg'
    master = job / (name + '.svg')
    copy_distinct(svg, raw_svg)
    if args.text_manifest:
        manifest = args.text_manifest.expanduser().resolve()
        recorded = job / 'text-manifest.json'
        copy_distinct(manifest, recorded)
        run_python('merge_live_text.py', '--input-svg', raw_svg,
                   '--text-manifest', recorded, '--output-svg', master)
    else:
        copy_distinct(raw_svg, master)

    audit = run_python('validate_vector_svg.py', '--svg', master)
    if audit.get('status') != 'PASS':
        raise ValueError('Master SVG did not pass vector validation')
    (job / 'vector-validation.json').write_text(json.dumps(audit, indent=2), encoding='utf-8')
    if args.application == 'ppt':
        cache = job / '.geometry-cache'
        run_python('prepare_geometry_cache.py', '--input', master,
                   '--output-dir', cache, '--job-id', name)
        run_python('cull_hidden_geometry.py', '--cache', cache / 'geometry-cache.json',
                   '--state', cache / 'drawing-state.json')
        command = ['--geometry-cache', cache / 'geometry-cache.json', '--output-pptx', output,
                   '--slide-index', str(args.slide_index)]
        if args.input_pptx:
            command += ['--input-pptx', args.input_pptx.expanduser().resolve()]
        if args.mode == 'live':
            if args.input_pptx:
                raise ValueError('Live mode starts a new visible deck. Use --mode file for a saved input presentation.')
            from live_session import start, submit, finish
            geometry = json.loads((cache / 'geometry-cache.json').read_text(encoding='utf-8'))
            start(root, geometry['view_box'], args.step_delay_ms, job_dir=job, save_mode=args.save_mode,host_application=args.host_application)
            submit(job, cache / 'geometry-cache.json')
            deadline = time.monotonic() + 600
            while True:
                renderer = finish(job, 10)
                if renderer.get('ok'):
                    break
                if time.monotonic() >= deadline:
                    raise RuntimeError(f'Live job exceeded its wait limit; partial file and status are retained in {job}')
                print(json.dumps({'status': 'drawing', 'job': name, 'worker': renderer.get('worker_status')}, ensure_ascii=False), flush=True)
        else:
            renderer = run_python('render_ooxml.py', *command)
        if args.mode == 'live' and not renderer.get('saved_by_worker'):
            deliverable = {'presentation_name': renderer.get('presentation_name'),
                           'suggested_save_path': str(output), 'saved_by_worker': False}
        else:
            if not output.is_file():
                raise RuntimeError('Renderer did not create a presentation')
            from pptx import Presentation
            Presentation(str(output))
            deliverable = {'pptx': str(output)}
    else:
        renderer = run_python('run_illustrator.py', '--input-svg', master,
                              '--output-root', root, '--job-name', name)
        if not output.is_file():
            raise RuntimeError('Illustrator did not save the requested output')
        deliverable = {'ai': str(output), 'png': str(job / (name + '.png'))}

    provenance.update(ok=True, status='completed_unsaved' if args.application == 'ppt' and args.mode == 'live' and not deliverable.get('pptx') else 'completed', master_svg=str(master),
                      recognized_svg_sha256=sha256(svg), backend=renderer,
                      mode=args.mode if args.application == 'ppt' else 'illustrator', **deliverable)
    (job / 'result.json').write_text(json.dumps(provenance, ensure_ascii=False, indent=2), encoding='utf-8')
    if request_file.exists():
        request_file.write_text(json.dumps(provenance, ensure_ascii=False, indent=2), encoding='utf-8')
    return provenance


def main() -> int:
    parser = argparse.ArgumentParser(description='image-ppt: current-agent vision, local editable output')
    source = parser.add_mutually_exclusive_group(required=True)
    source.add_argument('--input-image', type=Path)
    source.add_argument('--input-svg', type=Path)
    parser.add_argument('--recognized-svg', type=Path, help='SVG authored by the current agent from input-image')
    parser.add_argument('--text-manifest', type=Path)
    parser.add_argument('--output-root', required=True, type=Path)
    parser.add_argument('--application', choices=['ppt', 'ai'], default='ppt')
    parser.add_argument('--host-application',choices=HOSTS,help='User-selected editor; live mode asks for selection if omitted')
    parser.add_argument('--mode', choices=['live', 'file'], default='live' if os.name == 'nt' else 'file',
                        help='live creates native objects in the user-selected PowerPoint/WPS; file writes editable OOXML without desktop automation')
    parser.add_argument('--step-delay-ms', type=int, default=0)
    parser.add_argument('--save-mode', choices=['manual', 'final', 'checkpoints'], default='manual',
                        help='Live drawing leaves the document unsaved by default; opt in explicitly to automatic saving')
    parser.add_argument('--input-pptx', type=Path)
    parser.add_argument('--slide-index', type=int, default=0)
    parser.add_argument('--job-name')
    args = parser.parse_args()
    if args.input_svg and args.recognized_svg:
        parser.error('--recognized-svg is only used with --input-image')
    if args.slide_index < 0:
        parser.error('--slide-index cannot be negative')
    if not 0 <= args.step_delay_ms <= 10000:
        parser.error('--step-delay-ms must be between 0 and 10000')
    print(json.dumps(execute(args), ensure_ascii=False, separators=(',', ':')))
    return 0


if __name__ == '__main__':
    try:
        raise SystemExit(main())
    except Exception as error:
        print(json.dumps({'ok': False, 'status': 'failed', 'error': str(error)}, ensure_ascii=False), file=sys.stderr)
        raise SystemExit(1)
