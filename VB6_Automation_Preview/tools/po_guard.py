"""Bound the PDF worker runtime. Publish only completed responses; no database access."""
import os
from pathlib import Path
import subprocess
import sys
import tempfile

TIMEOUT_SECONDS = 30

def run_worker(worker, args, timeout=TIMEOUT_SECONDS):
    if len(args) < 2:
        raise ValueError('PDF and output path required')
    output = Path(args[1])
    # Temporary file in destination directory, allowing atomic replace on same volume.
    fd, name = tempfile.mkstemp(prefix='smilepo-', suffix='.tmp', dir=output.parent)
    os.close(fd)
    tmp = Path(name)
    try:
        cmd = [sys.executable, '-I', str(worker), args[0], str(tmp), *args[2:]]
        try:
            proc = subprocess.run(cmd, timeout=timeout, stdin=subprocess.DEVNULL,
                                  stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                  creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            if proc.returncode not in (0, 2) or not tmp.stat().st_size:
                raise RuntimeError('PDF worker failed without a valid response.')
            with tmp.open('rb') as f:
                marker = f.readline(32).strip()
            if (proc.returncode == 0 and marker not in (b'SMILEPO1', b'SMILEPO2', b'SMILEPO3', b'SMILEPO4')) or (proc.returncode == 2 and marker != b'ERROR'):
                raise RuntimeError('Invalid PDF worker response.')
            rc = proc.returncode
        except subprocess.TimeoutExpired:
            tmp.write_text('ERROR\nPDF reader timed out; review this file manually.\n', encoding='ascii')
            rc = 2
        except (OSError, RuntimeError):
            tmp.write_text('ERROR\nPDF worker failed; review this file manually.\n', encoding='ascii')
            rc = 2
        os.replace(tmp, output)
        return rc
    finally:
        tmp.unlink(missing_ok=True)

if __name__ == '__main__':
    sys.exit(run_worker(Path(__file__).with_name('po_reader.py'), sys.argv[1:]))
