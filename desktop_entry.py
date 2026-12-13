"""Install a per-user desktop launcher; no sudo and no system-wide changes."""
from pathlib import Path
import sys
from platform_support import data_directory


def exec_arg(value: str) -> str:
    # Desktop Exec quoting + desktop-entry value escaping, including literal %.
    if any(c in value for c in '\r\n\x00'):
        raise ValueError('Đường dẫn không được chứa ký tự xuống dòng hoặc NUL.')
    value = value.replace('%', '%%')
    value = ''.join('\\' + c if c in '\\"`$' else c for c in value)
    return '"' + value.replace('\\', '\\\\') + '"'


def install(root: Path) -> Path:
    root = root.resolve()
    if not (root / 'RUN.sh').is_file():
        raise FileNotFoundError(root / 'RUN.sh')
    directory = data_directory().parent / 'applications'
    directory.mkdir(parents=True, exist_ok=True)
    target = directory / 'excel-sheets-manager.desktop'
    target.write_text('[Desktop Entry]\nType=Application\nName=Excel Sheets Manager\n'
                      'Comment=Đối chiếu Excel và quản lý Google Sheets\n'
                      f'Exec=/bin/bash {exec_arg(str(root / "RUN.sh"))}\n'
                      'Icon=x-office-spreadsheet\nTerminal=false\nCategories=Office;Spreadsheet;\n', encoding='utf-8')
    return target


if __name__ == '__main__':
    print(install(Path(sys.argv[1])))
