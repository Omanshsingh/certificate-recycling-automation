"""Preserve an external save made while a workbook is being replaced."""
from contextlib import contextmanager
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from unittest.mock import patch
import workbook_store
from openpyxl import Workbook


class WorkbookReplaceConflictTests(unittest.TestCase):
    def test_external_save_after_release_is_preserved(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            target = root / 'register.xlsx'
            buffer = BytesIO()
            book = Workbook()
            book.save(buffer)
            book.close()
            original = buffer.getvalue()
            target.write_bytes(original)
            exclusive = workbook_store.exclusive_file
            changed = False

            @contextmanager
            def release_with_external_save(path, **kwargs):
                nonlocal changed
                with exclusive(path, **kwargs) as stream:
                    yield stream
                if Path(path) == target and not changed:
                    changed = True
                    target.write_bytes(b'external save')

            with patch.object(workbook_store, 'exclusive_file', release_with_external_save):
                with workbook_store.WorkbookSession(target, root / 'backups') as session:
                    with self.assertRaisesRegex(ValueError, 'changed while saving'):
                        session._persist(b'app update', exact=True)
            self.assertEqual(target.read_bytes(), b'external save')
            self.assertEqual(next((root / 'backups').iterdir()).read_bytes(), original)
