import ctypes
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile

import app


def desktop():
    buf = ctypes.create_unicode_buffer(32768)
    if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf):
        raise OSError('바탕화면 위치를 확인할 수 없습니다.')
    return Path(buf.value)


def install(folder):
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / '상한가 노트.exe'
    source = Path(__file__).resolve().parent / 'StockNote.exe'
    with tempfile.TemporaryDirectory(dir=folder) as tmp:
        staged = Path(tmp) / target.name
        shutil.copyfile(source, staged)
        workbook = folder / '상한가 기록.xlsx'
        if not workbook.exists():
            app.out = Path(tmp) / workbook.name
            app.save(app.date.today().isoformat(), [])
            try:
                app.out.rename(workbook)
            except FileExistsError:
                pass
        staged.replace(target)
    return target


if __name__ == '__main__':
    try:
        testing = len(sys.argv) == 3 and sys.argv[1] == '--test-folder'
        folder = Path(sys.argv[2]) if testing else desktop() / '상한가 노트'
        exe = install(folder)
        if not testing:
            os.startfile(str(folder))
            subprocess.Popen([str(exe)], cwd=folder,
                             env=dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT='1'))
    except Exception as exc:
        if not testing:
            ctypes.windll.user32.MessageBoxW(None, f'실행 중인 상한가 노트를 종료한 뒤 다시 시도하세요.\n{exc}', '설치 오류', 16)
        sys.exit(1)
