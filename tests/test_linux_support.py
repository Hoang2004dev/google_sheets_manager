import os
import stat
from pathlib import Path
from unittest.mock import patch

import pytest

from core import scan
from desktop_entry import install
from platform_support import data_directory, ensure_data_directory, private_write, open_directory


@pytest.mark.skipif(os.name != 'posix', reason='POSIX paths and permissions')
def test_xdg_data_and_private_write(tmp_path, monkeypatch):
    monkeypatch.setenv('XDG_DATA_HOME', str(tmp_path / 'xdg'))
    monkeypatch.setenv('LOCALAPPDATA', str(tmp_path / 'ignored'))
    directory = ensure_data_directory()
    assert directory == tmp_path / 'xdg' / 'ExcelSheetsManager'
    assert stat.S_IMODE(directory.stat().st_mode) == 0o700
    token = directory / 'token.json'
    private_write(token, 'first')
    private_write(token, 'updated')
    assert token.read_text() == 'updated'
    assert stat.S_IMODE(token.stat().st_mode) == 0o600
    assert list(directory.iterdir()) == [token]


@pytest.mark.skipif(os.name != 'posix', reason='POSIX paths')
def test_relative_xdg_ignored(monkeypatch, tmp_path):
    monkeypatch.setenv('HOME', str(tmp_path))
    monkeypatch.setenv('XDG_DATA_HOME', 'relative')
    assert data_directory() == tmp_path / '.local/share/ExcelSheetsManager'


@pytest.mark.skipif(os.name != 'posix', reason='Linux desktop launcher')
def test_desktop_launcher(tmp_path, monkeypatch):
    monkeypatch.setenv('XDG_DATA_HOME', str(tmp_path / 'xdg'))
    project = tmp_path / 'Dự án 100%'
    project.mkdir()
    (project / 'RUN.sh').touch()
    result = install(project)
    assert result.parent == tmp_path / 'xdg/applications'
    assert f'Exec=/bin/bash "{project}/RUN.sh"'.replace('%', '%%') in result.read_text()


@pytest.mark.skipif(os.name != 'posix', reason='Linux file manager')
def test_open_directory(tmp_path):
    with patch('platform_support.shutil.which', return_value='/usr/bin/xdg-open'), patch('platform_support.subprocess.Popen') as launch:
        open_directory(tmp_path)
        assert launch.call_args.args[0] == ['xdg-open', str(tmp_path)]


def test_office_lock_files_ignored(tmp_path):
    for name in ('~$file.xlsx', '.~lock.file.xlsx'):
        (tmp_path / name).write_text('lock')
    assert scan(tmp_path, False, False) == []
