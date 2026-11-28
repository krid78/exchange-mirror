"""Regression tests for "first manual sync works, the second one aborts"
and for the autostart path. Run: python -m unittest discover -s tests
"""

import os
import queue
import shutil
import tempfile
import threading
import time
import types
import unittest
from datetime import datetime, timedelta

import _fakes  # noqa: F401  (installs stubs before mirror/tray are imported)
from _fakes import Account, Appointment, FakeOutlook, install_fake_environment

import mirror
import tray


def wait_until(predicate, timeout=5.0):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if predicate():
            return True
        time.sleep(0.01)
    return predicate()


class SlowController(tray.SyncController):
    """Controller whose sync cycle only records concurrency."""

    def __init__(self, duration=0.3, results=None):
        super().__init__()
        self.duration = duration
        self.results = list(results or [])
        self.calls = []
        self.active = 0
        self.peak = 0
        self._count_lock = threading.Lock()

    def _sync_cycle(self):
        with self._count_lock:
            self.active += 1
            self.peak = max(self.peak, self.active)
            self.calls.append(time.monotonic())
        time.sleep(self.duration)
        with self._count_lock:
            self.active -= 1
        return self.results.pop(0) if self.results else tray.SYNC_OK


def live_loop_threads():
    return [t for t in threading.enumerate()
            if t.is_alive() and getattr(t, "_target", None) is not None
            and getattr(t._target, "__name__", "") == "_sync_loop"]


class SyncControllerTests(unittest.TestCase):
    def setUp(self):
        install_fake_environment(self, mirror, FakeOutlook(Account("a"), Account("b")))

    def test_default_tray_action_syncs_and_never_stops_the_loop(self):
        controller = SlowController(duration=0.01)
        self.addCleanup(controller.shutdown)
        items = tray.build_menu_items(controller, None, None, None)
        default = [i for i in items if getattr(i, "default", False)]
        self.assertEqual(len(default), 1)

        controller.start()
        for _ in range(2):  # two clicks on the icon
            default[0].action(None, None)
            time.sleep(0.05)
        self.assertTrue(controller.running, "second click must not stop automatic sync")
        self.assertTrue(wait_until(lambda: len(controller.calls) >= 2))

    def test_stop_and_start_during_a_cycle_leaves_a_single_loop(self):
        controller = SlowController(duration=0.3)
        controller.start()
        time.sleep(0.05)
        controller.stop()
        controller.start()
        time.sleep(0.6)  # old cycle finished; old loop must have exited
        try:
            self.assertEqual(len(live_loop_threads()), 1)
            self.assertEqual(controller.peak, 1)
        finally:
            controller.shutdown()
        self.assertTrue(wait_until(lambda: not live_loop_threads()))

    def test_manual_sync_during_running_cycle_is_skipped(self):
        controller = SlowController(duration=0.3)
        results = []
        first = controller.run_once(on_done=results.append)
        time.sleep(0.05)
        second = controller.run_once(on_done=results.append)
        first.join(2)
        second.join(2)
        self.assertEqual(controller.peak, 1)
        self.assertEqual(sorted(results), sorted([tray.SYNC_OK, tray.SYNC_BUSY]))

    def test_not_ready_outlook_is_retried_quickly(self):
        old = tray.NOT_READY_RETRY_SECONDS
        tray.NOT_READY_RETRY_SECONDS = (0.05,)
        self.addCleanup(setattr, tray, "NOT_READY_RETRY_SECONDS", old)
        controller = SlowController(duration=0.0, results=[tray.SYNC_NOT_READY, tray.SYNC_OK])
        controller.start()
        self.addCleanup(controller.shutdown)
        # Interval is 15 minutes; a second attempt soon means the retry path ran.
        self.assertTrue(wait_until(lambda: len(controller.calls) >= 2, timeout=2))

    def test_unreachable_outlook_reports_not_ready(self):
        client = __import__("sys").modules["win32com.client"]
        old = client.Dispatch
        client.Dispatch = lambda progid: (_ for _ in ()).throw(RuntimeError("not running"))
        self.addCleanup(setattr, client, "Dispatch", old)
        self.assertEqual(tray.SyncController()._run_one_sync(), tray.SYNC_NOT_READY)


class SyncAgainstFakeOutlookTests(unittest.TestCase):
    def setUp(self):
        self.a, self.b = Account("a"), Account("b")
        install_fake_environment(self, mirror, FakeOutlook(self.a, self.b))
        base = datetime.now().replace(hour=10, minute=0, second=0, microsecond=0)
        for day in range(3):
            Appointment(self.a.folder, saved=True, Subject=f"A-{day}",
                        Start=base + timedelta(days=day))

    def mirrors_in_b(self):
        return sorted(item.Subject for item in self.b.folder.items)

    def test_second_sequential_sync_keeps_mirrors_stable(self):
        controller = tray.SyncController()
        expected = ["[Mirror] A-0", "[Mirror] A-1", "[Mirror] A-2"]
        for _ in range(2):
            self.assertEqual(controller._run_one_sync(), tray.SYNC_OK)
            self.assertEqual(self.mirrors_in_b(), expected)

    def test_concurrent_manual_syncs_create_no_duplicates(self):
        self.b.folder.save_delay = 0.05
        controller = tray.SyncController()
        threads = [controller.run_once(), controller.run_once()]
        for thread in threads:
            thread.join(5)
        self.assertEqual(self.mirrors_in_b(), ["[Mirror] A-0", "[Mirror] A-1", "[Mirror] A-2"])

    def test_unreadable_chunk_is_skipped_without_aborting_the_cycle(self):
        mirror.config.SYNC_CHUNK_DAYS = 1
        self.a.folder.fail_restrict = 1  # first window read fails once
        controller = tray.SyncController()
        self.assertEqual(controller._run_one_sync(), tray.SYNC_OK)
        # Remaining windows were still processed in both directions.
        self.assertGreaterEqual(len(self.mirrors_in_b()), 2)

    def test_settings_sync_now_shows_the_sync_log(self):
        client = __import__("sys").modules["win32com.client"]
        fast = client.Dispatch
        client.Dispatch = lambda progid: (time.sleep(0.2), fast(progid))[1]
        ui_queue = queue.Queue()
        widget = types.SimpleNamespace(config=lambda **k: None, delete=lambda *a: None,
                                       insert=lambda *a: None, see=lambda *a: None)
        dialog = types.SimpleNamespace(_lbl_sync=widget, _txt_sync_log=widget,
                                       _ui_queue=ui_queue, _controller=tray.SyncController())
        tray.SettingsDialog._sync_now(dialog)
        self.assertTrue(wait_until(lambda: len(self.mirrors_in_b()) == 3))
        time.sleep(0.1)
        # Log lines plus the final status label update.
        self.assertGreater(ui_queue.qsize(), 5)
        self.assertFalse(any(isinstance(h, tray._TkTextHandler)
                             for h in mirror.log.handlers), "handler must be removed")


class ConfigDefaultsTests(unittest.TestCase):
    def test_existing_config_gets_auto_start_sync_enabled(self):
        tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, tmp, True)
        for name in ("DATA_DIR", "APP_DIR"):
            self.addCleanup(setattr, mirror, name, getattr(mirror, name))
            setattr(mirror, name, tmp)
        with open(os.path.join(tmp, "config.py"), "w", encoding="utf-8") as f:
            f.write('LOG_FILE = "mirror.log"\n')
        cfg = mirror._load_config()
        self.assertIs(cfg.AUTO_START_SYNC, True)
        with open(os.path.join(tmp, "config.py"), encoding="utf-8") as f:
            self.assertIn("AUTO_START_SYNC = True", f.read())


if __name__ == "__main__":
    unittest.main()
