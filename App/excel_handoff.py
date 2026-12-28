"""Release a register for an interactive dashboard write, never a background check."""
from contextlib import contextmanager
from contextvars import ContextVar
import os
from pathlib import Path
import shutil
import subprocess
import uuid


_ALLOWED = ContextVar('interactive_registers', default=frozenset())
WRITE_ACTIONS = frozenset({
    '/api/create', '/api/generate', '/api/manual/generate', '/api/complete',
    '/api/manual/complete', '/api/clients/add', '/api/clients/update',
    '/api/clients/followup', '/api/clients/resolve-issued-changes', '/api/clients/status',
    '/api/certificates/cancel', '/api/certificates/link-external', '/api/certificates/save-upload',
    '/api/certificates/save-upload-details', '/api/clients/remove', '/api/entries/delete',
})


@contextmanager
def interactive_writes(paths):
    token = _ALLOWED.set(frozenset(Path(p).resolve() for p in paths if p))
    try:
        yield
    finally:
        _ALLOWED.reset(token)


def can_release(path):
    return os.name == 'nt' and bool(_ALLOWED.get()) and Path(path).resolve() in _ALLOWED.get()


def save_and_close(path, backup_dir):
    """Ask only the running Excel instance that owns this exact file to release it."""
    shell = shutil.which('powershell.exe')
    if not shell or not can_release(path):
        return False
    path = Path(path).resolve()
    backup_dir = Path(backup_dir)
    backup_dir.mkdir(parents=True, exist_ok=True)
    backup = backup_dir / f'{path.stem}_before_excel_save_{uuid.uuid4().hex}{path.suffix}'
    env = dict(os.environ, COD_REGISTER_FILE=str(path), COD_REGISTER_BACKUP=str(backup.resolve()))
    script = Path(__file__).with_name('release_register.ps1').read_text(encoding='utf-8')
    try:
        result = subprocess.run(
            [shell, '-NoProfile', '-NonInteractive', '-STA', '-Command', script],
            capture_output=True, timeout=25, creationflags=subprocess.CREATE_NO_WINDOW, env=env)
    except subprocess.TimeoutExpired as exc:
        raise PermissionError(f'Excel did not finish saving {path.name}. Finish any open Excel prompt and retry.') from exc
    if result.returncode == 0:
        return True
    if result.returncode == 3:
        return False
    reason = {
        4: 'Finish editing the cell or respond to the Excel prompt, then retry.',
        5: 'Excel opened this register as read-only. Save your edits in a writable file first.',
        6: 'Excel could not confirm the save. Check the open workbook and its save location.',
        7: 'Excel cancelled the close. Check the open workbook for a prompt.',
        8: 'The backup could not be made. Check the workbook backup folder.',
    }.get(result.returncode, 'Excel could not release the register. Check Excel for a prompt and retry.')
    raise PermissionError(f'{path.name} — {reason}')
