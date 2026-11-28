"""Offline test doubles: stub the Windows/GUI dependencies and provide an
in-memory Outlook so tray/mirror can be exercised without a real profile.

Import this module before importing ``mirror`` or ``tray``.
"""

import logging
import os
import re
import sys
import time
import types
from datetime import datetime, timedelta

REPO_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if REPO_DIR not in sys.path:
    sys.path.insert(0, REPO_DIR)


class com_error(Exception):
    def __init__(self, hresult=-2147467259, excepinfo=None):
        super().__init__(hresult)
        self.hresult, self.excepinfo = hresult, excepinfo


def _install_stubs():
    pywintypes = types.ModuleType("pywintypes")
    pywintypes.com_error = com_error
    pythoncom = types.ModuleType("pythoncom")
    pythoncom.CoInitialize = lambda: None
    pythoncom.CoUninitialize = lambda: None
    win32com = types.ModuleType("win32com")
    client = types.ModuleType("win32com.client")
    client.Dispatch = lambda progid: (_ for _ in ()).throw(RuntimeError("no fake outlook"))
    win32com.client = client

    pystray = types.ModuleType("pystray")

    class MenuItem:
        def __init__(self, text, action=None, default=False, **kw):
            self.text, self.action, self.default = text, action, default

    class Menu:
        SEPARATOR = object()

        def __init__(self, *items):
            self.items = items

    pystray.MenuItem, pystray.Menu = MenuItem, Menu
    pystray.Icon = object

    pil = types.ModuleType("PIL")
    pil.Image = types.ModuleType("PIL.Image")
    pil.ImageDraw = types.ModuleType("PIL.ImageDraw")
    tkcalendar = types.ModuleType("tkcalendar")
    tkcalendar.DateEntry = object

    modules = {
        "pywintypes": pywintypes, "pythoncom": pythoncom, "win32com": win32com,
        "win32com.client": client, "pystray": pystray, "PIL": pil,
        "PIL.Image": pil.Image, "PIL.ImageDraw": pil.ImageDraw, "tkcalendar": tkcalendar,
    }
    for name, module in modules.items():
        # Always replace: with the real packages installed (e.g. in CI) the
        # tests must still never touch COM, a tray icon or Tk widgets.
        sys.modules[name] = module


_install_stubs()
logging.getLogger("mirror").addHandler(logging.NullHandler())  # no stderr noise


# --------------------------------------------------------------- fake Outlook
class _Prop:
    def __init__(self, value):
        self.Value = value


class _UserProperties:
    def __init__(self):
        self._props = {}

    def Find(self, name):
        return self._props.get(name)

    def Add(self, name, _type):
        self._props[name] = _Prop(None)
        return self._props[name]


class _Recipients:
    Count = 0


class Appointment:
    _counter = 0

    def __init__(self, folder, saved=False, **fields):
        Appointment._counter += 1
        self.folder = folder
        self.EntryID = f"E{Appointment._counter}"
        self.Class = 26
        self.RecurrenceState = 0
        self.UserProperties = _UserProperties()
        self.Recipients = _Recipients()
        self.Subject = self.Body = self.Location = self.Categories = ""
        self.RequiredAttendees = self.OptionalAttendees = ""
        self.Start = self.End = datetime.now()
        self.Duration = 30
        self.AllDayEvent = False
        self.BusyStatus = 2
        self.ReminderSet = True
        self.Sensitivity = 0
        self.MeetingStatus = 1
        self.saved = saved
        self.__dict__.update(fields)
        if saved:
            folder.items.append(self)

    def Save(self):
        time.sleep(self.folder.save_delay)  # widen race windows like real COM latency
        if not self.saved:
            self.folder.items.append(self)
            self.saved = True

    def Delete(self):
        self.folder.items.remove(self)


class _Collection:
    def __init__(self, items):
        self.items, self._i = items, 0

    def GetFirst(self):
        self._i = 0
        return self.GetNext()

    def GetNext(self):
        if self._i >= len(self.items):
            return None
        self._i += 1
        return self.items[self._i - 1]


class _Items(_Collection):
    IncludeRecurrences = False

    def __init__(self, folder):
        super().__init__(list(folder.items))
        self.folder = folder

    def Sort(self, _key):
        self.items.sort(key=lambda a: a.Start)

    def Restrict(self, restriction):
        if self.folder.fail_restrict:
            self.folder.fail_restrict -= 1
            raise com_error()
        lo, hi = re.findall(r"'(\d{4}/\d\d/\d\d)", restriction)
        lo = datetime.strptime(lo, "%Y/%m/%d")
        hi = datetime.strptime(hi, "%Y/%m/%d") + timedelta(days=1)
        return _Collection([a for a in self.items if lo <= a.Start < hi])

    def Add(self, _type):
        return Appointment(self.folder)


class Folder:
    def __init__(self):
        self.items = []
        self.save_delay = 0.0
        self.fail_restrict = 0

    @property
    def Items(self):
        return _Items(self)


class Account:
    def __init__(self, name):
        self.DisplayName = name
        self.SmtpAddress = f"{name}@example.test"
        self.folder = Folder()
        self.DeliveryStore = types.SimpleNamespace(GetDefaultFolder=lambda _n: self.folder)


class FakeOutlook:
    def __init__(self, *accounts):
        self.accounts = list(accounts)
        namespace = types.SimpleNamespace(Accounts=types.SimpleNamespace(
            Count=len(self.accounts), Item=lambda i: self.accounts[i - 1]))
        self.GetNamespace = lambda _name: namespace


def make_config(**overrides):
    values = dict(
        SYNC_INTERVAL_MINUTES=15, SYNC_PAST_DAYS=1, SYNC_FUTURE_DAYS=20,
        SYNC_START_DATE="", SYNC_END_DATE="", SYNC_CHUNK_DAYS=7, DRY_RUN=False,
        MIRROR_SUBJECT_PREFIX="[Mirror] ", MIRROR_CATEGORY="Mirrored",
        ACCOUNT_A="", ACCOUNT_B="", DO_NOT_SYNC_CATEGORY="DoNotSync",
        SECRET_CATEGORY="Secret", ANONYMIZE_ALL=False, ANONYMIZED_SUBJECT="Belegt",
        LOG_FILE="mirror.log", AUTO_START_SYNC=True, START_ON_WINDOWS_LOGIN=False,
    )
    values.update(overrides)
    return types.SimpleNamespace(**values)


def install_fake_environment(testcase, mirror_module, outlook, config=None):
    """Point mirror at an in-memory config/Outlook for one test."""
    config = config or make_config()
    patches = {
        "_load_config": lambda: config,
        "config": config,
        "log": logging.getLogger("mirror"),
        "_initialized": True,
        "get_category_separator": lambda: ";",
        "clear_formatted_body": lambda item: None,
    }
    for name, value in patches.items():
        old = getattr(mirror_module, name)
        setattr(mirror_module, name, value)
        testcase.addCleanup(setattr, mirror_module, name, old)
    client = sys.modules["win32com.client"]
    old_dispatch = client.Dispatch
    client.Dispatch = lambda progid: outlook
    testcase.addCleanup(setattr, client, "Dispatch", old_dispatch)
    logging.getLogger("mirror").setLevel(logging.DEBUG)
    return config
