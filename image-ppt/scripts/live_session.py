"""Local incremental authoring bridge: append native geometry as the agent draws it."""
from __future__ import annotations

import argparse
from contextlib import contextmanager
import json
import math
import os
from pathlib import Path
import subprocess
import sys
import time
import uuid

SCRIPTS = Path(__file__).resolve().parent
from host_selection import HOSTS, choice_request


def read_json(path: Path) -> dict:
    return json.loads(path.read_text(encoding='utf-8-sig'))


def atomic_json(path: Path, value: dict) -> None:
    temporary = path.with_name(path.name + '.tmp')
    temporary.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding='utf-8')
    os.replace(temporary, path)


def new_job(root: Path) -> Path:
    root.mkdir(parents=True, exist_ok=True)
    for number in range(1, 100000):
        candidate = root / f'image_ppt_{number}'
        try:
            candidate.mkdir()
            return candidate
        except FileExistsError:
            continue
    raise RuntimeError('No free job directory')


def append_records(path: Path, records: list[dict]) -> None:
    with path.open('ab', buffering=0) as stream:
        for record in records:
            stream.write((json.dumps(record, ensure_ascii=False, separators=(',', ':')) + '\n').encode('utf-8'))
        os.fsync(stream.fileno())


@contextmanager
def session_lock(folder: Path):
    path = folder / '.append.lock'
    descriptor = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    os.close(descriptor)
    try:
        yield
    finally:
        path.unlink()


def current_status(folder: Path) -> dict:
    path = folder / 'live-status.json'
    if path.exists():
        for _ in range(5):
            try:
                return read_json(path)
            except (OSError, ValueError):
                time.sleep(0.05)
    return {'status': 'starting', 'object_count': 0}


def wait_status(folder: Path, seconds: float, until_finished=False) -> dict:
    deadline = time.monotonic() + seconds
    while True:
        status = current_status(folder)
        value = status.get('status', '')
        if value in {'failed', 'completed'} or (not until_finished and value not in {'starting', ''}):
            return status
        if time.monotonic() >= deadline:
            return status
        time.sleep(0.1)


def start(root: Path, view_box: list[float], step_ms=0, timeout=600, job_dir: Path | None=None, save_mode='manual', host_application=None) -> dict:
    if host_application not in HOSTS:
        return choice_request()
    if os.name != 'nt':
        raise RuntimeError('Live native presentation authoring currently requires Windows; use --mode file elsewhere')
    if len(view_box) != 4 or not all(math.isfinite(x) for x in view_box) or view_box[2] <= 0 or view_box[3] <= 0:
        raise ValueError('A finite positive canvas view-box is required')
    if not 0 <= step_ms <= 10000:
        raise ValueError('Step delay must be between 0 and 10000 milliseconds')
    folder = job_dir.resolve() if job_dir else new_job(root.expanduser().resolve())
    output = folder / (folder.name + '.pptx')
    queue = folder / 'live-commands.jsonl'
    queue.touch(exist_ok=False)
    append_records(queue, [{'type': 'canvas', 'view_box': view_box}])
    meta = {
        'skill': 'image-ppt', 'mode': 'live', 'recognition_provider': 'current-codex-agent',
        'save_mode': save_mode,
        'host_application': host_application,
        'view_box': view_box, 'queue_path': str(queue), 'output_pptx': str(output),
        'session_dir': str(folder), 'submitted_atoms': 0, 'submissions': 0, 'finished': False,
    }
    atomic_json(folder / 'live-session.json', meta)
    command = ['powershell.exe', '-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass', '-File',
               str(SCRIPTS / 'run_live_powerpoint.ps1'), '-QueuePath', str(queue),
               '-OutputPptx', str(output), '-StatusPath', str(folder / 'live-status.json'),
               '-EventsPath', str(folder / 'live-events.jsonl'), '-StepDelayMs', str(step_ms),
               '-QueueTimeoutSeconds', str(timeout), '-SaveMode', save_mode,
               '-HostApplication', host_application, '-Foreground']
    if save_mode == 'checkpoints':
        command += ['-CheckpointEvery', '20']
    with (folder / 'worker.log').open('wb') as log:
        process = subprocess.Popen(command, stdin=subprocess.DEVNULL, stdout=log,
                                   stderr=subprocess.STDOUT, creationflags=subprocess.CREATE_NO_WINDOW)
    meta['worker_pid'] = process.pid
    atomic_json(folder / 'live-session.json', meta)
    status = wait_status(folder, 15)
    if status.get('status') == 'failed' or process.poll() is not None:
        raise RuntimeError(f'Live PowerPoint startup failed; inspect {folder / "worker.log"}: {status}')
    return {'ok': True, 'status': 'live_session_started', **meta, 'worker_status': status,
            'instruction': 'Append new geometry while authoring. The visible slide starts empty; finish only after the final object.'}


def submit(folder: Path, cache_path: Path) -> dict:
    folder = folder.expanduser().resolve()
    cache = read_json(cache_path)
    if cache.get('schema_version') != 3:
        raise ValueError('Expected geometry cache schema 3')
    with session_lock(folder):
        meta = read_json(folder / 'live-session.json')
        if meta['finished']:
            raise ValueError('This live session is already finished')
        status = current_status(folder)
        if status.get('status') in {'failed', 'completed'}:
            raise RuntimeError(f'Worker cannot accept more objects: {status}')
        if any(abs(float(a)-float(b)) > 1e-6 for a, b in zip(meta['view_box'], cache['view_box'])):
            raise ValueError('Fragment and live slide must use the same view-box')
        from normalize_live_geometry import normalize
        original_cache = cache
        cache, normalization = normalize(cache, tolerance=0.02)
        host_application=meta.get('host_application')
        if host_application not in HOSTS:
            raise ValueError('This session has no explicit host selection; do not guess an application')
        if host_application == 'wps':
            from wps_geometry import adapt_for_wps
            cache, wps_report=adapt_for_wps(cache,tolerance=0.02)
            normalization['wps_compatibility']=wps_report
        submission_dir = folder / 'submissions' / (f'{meta["submissions"]+1:04d}-' + uuid.uuid4().hex[:8])
        submission_dir.mkdir(parents=True)
        atoms = cache.get('atoms', [])
        if not original_cache.get('atoms'):
            raise ValueError('Fragment contains no source geometry or live text')
        records = []
        mapping = []
        for index, atom in enumerate(atoms, start=meta['submitted_atoms'] + 1):
            atom = dict(atom)
            former_name = atom.get('objectName')
            atom['objectName'] = f'IMAGE_PPT_LIVE_{index:06d}'
            records.append({'type': 'atom', 'atom': atom})
            mapping.append({'normalizer_name': former_name, 'live_name': atom['objectName'],
                            'source_id': atom.get('sourceId'), 'live_index': index})
        cache['atoms'] = [record['atom'] for record in records]
        normalization['live_object_mapping'] = mapping
        normalization['no_visible_output'] = not bool(atoms)
        atomic_json(submission_dir / 'source-geometry.json', original_cache)
        atomic_json(submission_dir / 'native-geometry.json', cache)
        atomic_json(submission_dir / 'normalization.json', normalization)
        append_records(Path(meta['queue_path']), records)
        meta['submitted_atoms'] += len(atoms)
        meta['submissions'] += 1
        atomic_json(folder / 'live-session.json', meta)
    return {'ok': True, 'status': 'submitted', 'new_atoms': len(atoms),
            'submitted_atoms': meta['submitted_atoms'], 'session_dir': str(folder),
            'normalization_report': str(submission_dir / 'normalization.json')}


def submit_svg(folder: Path, svg: Path) -> dict:
    folder, svg = folder.expanduser().resolve(), svg.expanduser().resolve()
    import tempfile
    with tempfile.TemporaryDirectory(prefix='geometry-', dir=folder) as temporary:
        validate = subprocess.run([sys.executable, '-X', 'utf8', str(SCRIPTS / 'validate_vector_svg.py'), '--svg', str(svg)],
                                  capture_output=True, text=True, encoding='utf-8')
        if validate.returncode:
            raise ValueError(validate.stderr or validate.stdout)
        validation = json.loads(validate.stdout)
        if validation.get('status') != 'PASS':
            raise ValueError(f'Invalid vector fragment: {validation}')
        prepare = subprocess.run([sys.executable, '-X', 'utf8', str(SCRIPTS / 'prepare_geometry_cache.py'), '--input', str(svg),
                                  '--output-dir', temporary, '--job-id', 'image_ppt_live'],
                                 capture_output=True, text=True, encoding='utf-8')
        if prepare.returncode:
            raise ValueError(prepare.stderr or prepare.stdout)
        return submit(folder, Path(temporary) / 'geometry-cache.json')


def finish(folder: Path, wait_seconds=30) -> dict:
    folder = folder.expanduser().resolve()
    with session_lock(folder):
        meta = read_json(folder / 'live-session.json')
        if not meta['finished']:
            append_records(Path(meta['queue_path']), [{'type': 'finish'}])
            meta['finished'] = True
            atomic_json(folder / 'live-session.json', meta)
    status = wait_status(folder, wait_seconds, until_finished=True)
    if status.get('status') == 'failed':
        raise RuntimeError(f'Live drawing stopped; partial work remains open without automatic saving: {status}')
    completed = status.get('status') == 'completed'
    worker_saved = bool(status.get('saved_by_worker', False))
    result = {'ok': completed, 'status': 'completed_unsaved' if completed and not worker_saved else status.get('status'),
              'submitted_atoms': meta['submitted_atoms'], 'worker_status': status,
              'session_dir': str(folder), 'mode': 'live', 'saved_by_worker': worker_saved,
              'suggested_save_path': meta['output_pptx'], 'presentation_name': status.get('presentation_name')}
    result['host_application']=meta.get('host_application')
    if completed and worker_saved:
        from pptx import Presentation
        deck = Presentation(meta['output_pptx'])
        result['pptx'] = meta['output_pptx']
        result['saved_slides'] = len(deck.slides)
        result['saved_native_objects'] = len(deck.slides[0].shapes)
    if completed:
        atomic_json(folder / 'result.json', result)
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description='Incremental live PowerPoint authoring; no inference service')
    commands = parser.add_subparsers(dest='command', required=True)
    start_parser = commands.add_parser('start')
    start_parser.add_argument('--output-root', type=Path, required=True)
    start_parser.add_argument('--view-box', nargs=4, type=float, required=True)
    start_parser.add_argument('--step-delay-ms', type=int, default=0)
    start_parser.add_argument('--timeout-seconds', type=int, default=600)
    start_parser.add_argument('--save-mode', choices=['manual', 'final', 'checkpoints'], default='manual')
    start_parser.add_argument('--host-application', choices=HOSTS)
    for name in ['append-svg', 'append-cache', 'finish', 'status']:
        sub = commands.add_parser(name)
        sub.add_argument('--session', type=Path, required=True)
        if name == 'append-svg':
            sub.add_argument('--svg', type=Path, required=True)
        elif name == 'append-cache':
            sub.add_argument('--cache', type=Path, required=True)
        else:
            sub.add_argument('--wait-seconds', type=float, default=0 if name == 'status' else 30)
    args = parser.parse_args()
    if args.command == 'start':
        result = start(args.output_root, args.view_box, args.step_delay_ms, args.timeout_seconds, save_mode=args.save_mode,host_application=args.host_application)
    elif args.command == 'append-svg':
        result = submit_svg(args.session, args.svg)
    elif args.command == 'append-cache':
        result = submit(args.session, args.cache)
    elif args.command == 'finish':
        result = finish(args.session, args.wait_seconds)
    else:
        result = wait_status(args.session, args.wait_seconds, until_finished=bool(args.wait_seconds))
    print(json.dumps(result, ensure_ascii=False, separators=(',', ':')))
    return 0


if __name__ == '__main__':
    try:
        raise SystemExit(main())
    except Exception as error:
        print(json.dumps({'ok': False, 'status': 'failed', 'error': str(error)}, ensure_ascii=False), file=sys.stderr)
        raise SystemExit(1)
