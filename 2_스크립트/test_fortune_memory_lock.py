"""Isolated tests for single-writer memory harvest and safe staging."""
import errno
import io
import json
import os
from pathlib import Path
import sys
import types
import unittest
from unittest.mock import MagicMock, Mock, patch

import fortune_memory as fm


class HarvestLockTest(unittest.TestCase):
    @unittest.skipUnless(sys.platform.startswith("linux") and hasattr(os, "memfd_create"),
                         "real lock test uses a Linux memory-backed file")
    def test_second_owner_cannot_harvest_until_first_releases(self):
        fd = os.memfd_create("synthetic-harvest-lock")
        self.addCleanup(os.close, fd)
        # Reopen once per owner to get distinct open file descriptions, without a disk file.
        lock = types.SimpleNamespace(open=lambda *args: open(f"/proc/self/fd/{fd}", "a+b"))
        path = types.SimpleNamespace(suffix=".json", with_suffix=lambda _: lock)
        run = Mock()
        with (patch.object(fm, "MEMORY_PATH", path), patch.object(fm, "_harvest_unlocked", run)):
            with fm.harvest_lock():
                with self.assertRaises(fm.HarvestBusyError):
                    fm.harvest()
                run.assert_not_called()
            fm.harvest()
            run.assert_called_once_with()

    def test_windows_contention_maps_to_clear_error(self):
        f = MagicMock()
        stream = f.open.return_value.__enter__.return_value
        path = Mock(suffix=".json")
        path.with_suffix.return_value = f
        msvcrt = types.SimpleNamespace(LK_NBLCK=2, locking=Mock(side_effect=OSError(errno.EACCES, "busy")))
        with (patch.object(fm, "MEMORY_PATH", path), patch.object(fm.os, "name", "nt"),
              patch.dict(sys.modules, {"msvcrt": msvcrt})):
            with self.assertRaises(fm.HarvestBusyError):
                fm.harvest()
        stream.seek.assert_called_once_with(0)
        msvcrt.locking.assert_called_once_with(stream.fileno.return_value, 2, 1)
        f.open.return_value.__exit__.assert_called_once()

    def test_existing_file_is_not_replaced_when_staging_fails(self):
        memory = Path("fortune_memory.json")
        writer = MagicMock()
        writer.__enter__.return_value = writer
        writer.name = ".fortune_memory.json.synthetic.tmp"
        writer.write.side_effect = OSError("synthetic write error")
        with (patch.object(fm, "MEMORY_PATH", memory),
              patch.object(fm.tempfile, "NamedTemporaryFile", return_value=writer) as temporary,
              patch.object(fm.os, "replace") as replace, patch.object(Path, "unlink") as cleanup):
            with self.assertRaises(OSError):
                fm.save_memory({"version": 1, "entries": {}})
            replace.assert_not_called()
            cleanup.assert_called_once_with(missing_ok=True)
            self.assertFalse(temporary.call_args.kwargs["delete"])

    def test_staging_stream_is_closed_before_replacement(self):
        memory = Path("fortune_memory.json")
        stream = io.StringIO()
        stream.name = ".fortune_memory.json.synthetic.tmp"
        captured = []
        ctx = MagicMock()
        ctx.__enter__.return_value = stream
        ctx.__exit__.side_effect = lambda *unused: (captured.append(stream.getvalue()), stream.close())[1]
        content = {"version": 1, "entries": {"합성": "확인"}}

        def replace(source, target):
            self.assertTrue(stream.closed)
            self.assertEqual(source, Path(stream.name))
            self.assertEqual(target, memory)

        with (patch.object(fm, "MEMORY_PATH", memory),
              patch.object(fm.tempfile, "NamedTemporaryFile", return_value=ctx),
              patch.object(fm.os, "replace", side_effect=replace) as operation,
              patch.object(Path, "unlink")):
            fm.save_memory(content)
            operation.assert_called_once()
        self.assertEqual(json.loads(captured[0]), content)


if __name__ == "__main__":
    unittest.main()
