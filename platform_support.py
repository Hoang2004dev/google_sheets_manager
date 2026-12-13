"""Small platform layer; sheet operations are independent of the desktop OS."""
from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
import webbrowser
from pathlib import Path

APP_NAME = 'ExcelSheetsManager'


def data_directory() -> Path:
    if os.name == 'nt':
        base = Path(os.environ.get('LOCALAPPDATA') or Path.home() / 'AppData' / 'Local')
    else:
        xdg = Path(os.environ.get('XDG_DATA_HOME') or '')
        base = xdg if xdg.is_absolute() else Path.home() / '.local' / 'share'
    return base / APP_NAME


def ensure_data_directory() -> Path:
    path = data_directory()
    path.mkdir(parents=True, exist_ok=True, mode=0o700)
    if os.name == 'posix':
        path.chmod(0o700)
        # Protect files created by older releases as well.
        for name in ('token.json', 'config.json', 'activity.log'):
            file = path / name
            if file.is_file() and not file.is_symlink():
                file.chmod(0o600)
        for file in path.glob('job_*.json'):
            if file.is_file() and not file.is_symlink():
                file.chmod(0o600)
    return path


def private_write(path: Path, text: str) -> None:
    """Write atomically, with private permissions from creation on POSIX."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
    fd, tmp = tempfile.mkstemp(prefix='.' + path.name + '.', dir=path.parent)
    try:
        with os.fdopen(fd, 'w', encoding='utf-8') as stream:
            stream.write(text)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(tmp, path)
    finally:
        Path(tmp).unlink(missing_ok=True)


def open_directory(path: Path) -> None:
    if os.name == 'nt':
        os.startfile(path)
    elif shutil.which('xdg-open'):
        subprocess.Popen(['xdg-open', str(path)], stdin=subprocess.DEVNULL,
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                         start_new_session=True)
    elif not webbrowser.open(path.as_uri()):
        raise RuntimeError('Không tìm thấy ứng dụng mở thư mục: ' + str(path))
