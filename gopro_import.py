"""
GoPro Auto Import
Windows desktop application — MTP access via Windows Shell COM API.
Works with any GoPro camera connected as a portable device (no drive letter).
"""

import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import os
import sys
import json
import logging
import datetime
import winreg
import shutil
import struct
import time
import subprocess
import tempfile
import ctypes
from pathlib import Path
from dataclasses import dataclass, field
from typing import Optional

try:
    import win32com.client
    import win32api
    import win32con
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False

try:
    import wpd_copy
    HAS_WPD = wpd_copy.WPD_AVAILABLE
except Exception:
    HAS_WPD = False
    wpd_copy = None

MEDIA_EXTENSIONS = frozenset({'.mp4', '.jpg', '.jpeg', '.gpr', '.lrv', '.thm'})

APP_NAME = "GoPro_Import"
CONFIG_PATH = Path(os.environ.get('APPDATA', '.')) / APP_NAME / 'config.json'
LOG_PATH    = Path(os.environ.get('APPDATA', '.')) / APP_NAME / 'gopro_import.log'


# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------

def load_config() -> dict:
    if CONFIG_PATH.exists():
        try:
            return json.loads(CONFIG_PATH.read_text(encoding='utf-8'))
        except Exception:
            pass
    return {
        'dest_folder': str(Path.home() / 'Pictures' / 'GoPro'),
        'delete_after': True,
        'autostart': False,
    }


def save_config(cfg: dict):
    CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    CONFIG_PATH.write_text(json.dumps(cfg, indent=2, ensure_ascii=False), encoding='utf-8')


# ---------------------------------------------------------------------------
# Shell namespace helpers
# ---------------------------------------------------------------------------

def _get_shell():
    return win32com.client.Dispatch("Shell.Application")


def _is_gopro_name(name: str) -> bool:
    """Return True if the device name looks like any GoPro camera."""
    low = name.lower()
    return 'gopro' in low or 'hero' in low or 'fusion' in low or 'max' in low and 'gopro' in low


def enumerate_mtp_devices() -> list[dict]:
    """
    Return list of dicts {'name', 'path', 'is_gopro'} for portable/MTP devices.
    MTP devices appear under "My Computer" without a drive letter.
    """
    devices = []
    if not HAS_WIN32:
        return devices
    try:
        shell = _get_shell()
        computer = shell.NameSpace(17)  # CSIDL_DRIVES = My Computer
        if computer is None:
            return devices
        for item in computer.Items():
            try:
                path = str(item.Path)
                name = str(item.Name)
                # Drive letters look like "C:\", MTP paths look like "::{...}"
                is_drive = len(path) <= 3 and path[1:3] == ':\\'
                if not is_drive:
                    devices.append({
                        'name': name,
                        'path': path,
                        'is_gopro': _is_gopro_name(name),
                    })
            except Exception:
                pass
    except Exception as e:
        logging.warning(f"enumerate_mtp_devices: {e}")
    return devices


def get_folder_for_path(path: str):
    """Return Shell NameSpace folder for a device path."""
    try:
        shell = _get_shell()
        return shell.NameSpace(path)
    except Exception as e:
        logging.error(f"get_folder_for_path({path!r}): {e}")
        return None


def navigate_to_dcim(device_path: str):
    """
    Open the DCIM folder on a GoPro / MTP device.
    GoPro structure: device → Internal Storage (or root) → DCIM → 100GOPRO
    Returns (folder, base_folder_item) or (None, None).
    """
    try:
        shell = _get_shell()
        ns = shell.NameSpace(device_path)
        if ns is None:
            return None, None

        # Candidates for the internal storage sub-folder
        for sub_name in ('Internal Storage', 'GoPro Files', ''):
            if sub_name:
                item = ns.ParseName(sub_name)
                if item is None:
                    continue
                sub_ns = item.GetFolder
            else:
                sub_ns = ns  # try root directly

            if sub_ns is None:
                continue

            dcim_item = sub_ns.ParseName('DCIM')
            if dcim_item is not None:
                dcim_folder = dcim_item.GetFolder
                if dcim_folder is not None:
                    return dcim_folder, dcim_item

        # Fallback: return root folder
        return ns, None
    except Exception as e:
        logging.error(f"navigate_to_dcim: {e}")
        return None, None


# ---------------------------------------------------------------------------
# File date helpers
# ---------------------------------------------------------------------------

def _try_read_jpeg_datetime(shell_item) -> Optional[datetime.datetime]:
    """Read DateTimeOriginal from JPEG EXIF via Shell extended properties."""
    try:
        # Shell detail column 12 = "Date taken" for images
        parent = shell_item.Parent
        if parent is None:
            return None
        s = parent.GetDetailsOf(shell_item, 12)  # "Date taken"
        if s:
            return _parse_shell_date(s)
    except Exception:
        pass
    return None


def _shell_item_date(folder, item) -> Optional[datetime.datetime]:
    """Try several shell detail columns for a file date."""
    for col in (3, 4, 12):  # 3=Date modified, 4=Date created, 12=Date taken
        try:
            s = folder.GetDetailsOf(item, col)
            if s:
                dt = _parse_shell_date(s)
                if dt:
                    return dt
        except Exception:
            pass
    return None


_DATE_FORMATS = (
    '%d.%m.%Y %H:%M',
    '%d.%m.%Y %H:%M:%S',
    '%Y-%m-%d %H:%M:%S',
    '%Y-%m-%dT%H:%M:%S',
    '%m/%d/%Y %H:%M',
    '%m/%d/%Y %I:%M %p',
    '%m/%d/%Y %H:%M:%S',
)


def _parse_shell_date(s: str) -> Optional[datetime.datetime]:
    if not s:
        return None
    s = s.strip().lstrip('‎').lstrip('‏').strip()
    for fmt in _DATE_FORMATS:
        try:
            return datetime.datetime.strptime(s, fmt)
        except ValueError:
            pass
    return None


def _shell_item_size(folder, item) -> int:
    """Return file size from shell detail column 1 (Size)."""
    try:
        s = folder.GetDetailsOf(item, 1)  # "Size"
        if s:
            # Remove thousands separators and units (e.g. "12 345 KB", "1,234 bytes")
            s = s.strip()
            # Try to extract number
            digits = ''.join(c for c in s if c.isdigit())
            if digits:
                val = int(digits)
                # If unit is KB/MB multiply
                if 'KB' in s.upper() or 'КБ' in s.upper():
                    val *= 1024
                elif 'MB' in s.upper() or 'МБ' in s.upper():
                    val *= 1024 * 1024
                elif 'GB' in s.upper() or 'ГБ' in s.upper():
                    val *= 1024 * 1024 * 1024
                return val
    except Exception:
        pass
    try:
        return int(item.Size)
    except Exception:
        return 0


# ---------------------------------------------------------------------------
# Recursive file collection
# ---------------------------------------------------------------------------

@dataclass
class FileInfo:
    name: str
    shell_item: object
    parent_folder: object   # Shell NameSpace folder containing the item
    size: int = 0
    date: Optional[datetime.datetime] = None


def collect_media_files(folder, depth: int = 0, max_depth: int = 6) -> list[FileInfo]:
    """Recursively collect media files from a Shell namespace folder."""
    result = []
    if folder is None or depth > max_depth:
        return result
    try:
        items = folder.Items()
    except Exception:
        return result

    for item in items:
        try:
            name = str(item.Name)
        except Exception:
            continue

        if item.IsFolder:
            try:
                sub_folder = item.GetFolder
                result.extend(collect_media_files(sub_folder, depth + 1, max_depth))
            except Exception:
                pass
        else:
            ext = Path(name).suffix.lower()
            if ext in MEDIA_EXTENSIONS:
                size = _shell_item_size(folder, item)
                date = _shell_item_date(folder, item)
                result.append(FileInfo(
                    name=name,
                    shell_item=item,
                    parent_folder=folder,
                    size=size,
                    date=date,
                ))
    return result


# ---------------------------------------------------------------------------
# Copy + verify
# ---------------------------------------------------------------------------

def _wait_for_file(path: Path, expected_size: int, timeout: float = 30.0) -> bool:
    """
    Wait until the file appears and reaches expected_size.
    Shell CopyHere is asynchronous — we must poll.
    """
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            if path.exists():
                actual = path.stat().st_size
                if expected_size > 0:
                    if actual == expected_size:
                        return True
                    # Still copying — wait
                else:
                    # Size unknown — just check file exists and is non-empty
                    if actual > 0:
                        return True
        except OSError:
            pass
        time.sleep(0.5)
    return False


def copy_file_to_dest(fi: FileInfo, dest_dir: Path) -> bool:
    """
    Copy a single file to dest_dir using Shell CopyHere.
    Returns True if copy verified successfully.
    """
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest_file = dest_dir / fi.name

    try:
        shell = _get_shell()
        dest_ns = shell.NameSpace(str(dest_dir))
        if dest_ns is None:
            logging.error(f"copy: NameSpace({dest_dir}) is None")
            return False

        # Flags: 4=no progress dialog, 16=yes to all, 512=no error UI, 1024=no confirm
        FOF_FLAGS = 4 | 16 | 512 | 1024
        dest_ns.CopyHere(fi.shell_item, FOF_FLAGS)

        # CopyHere is async — poll for completion
        ok = _wait_for_file(dest_file, fi.size, timeout=60.0)
        return ok
    except Exception as e:
        logging.error(f"copy_file_to_dest({fi.name}): {e}")
        return False


def verify_file(dest_file: Path, expected_size: int) -> bool:
    """Size-based verification."""
    try:
        if not dest_file.exists():
            return False
        actual = dest_file.stat().st_size
        if expected_size > 0:
            return actual == expected_size
        return actual > 0
    except Exception:
        return False


def delete_shell_item(item) -> bool:
    """
    Delete a file on an MTP device via Shell verb.
    'delete' verb moves to recycle bin if available, otherwise permanent.
    """
    try:
        item.InvokeVerb('delete')
        return True
    except Exception as e:
        logging.warning(f"delete_shell_item verb failed: {e}")

    # Fallback: try DoIt on selection
    try:
        shell = _get_shell()
        # Use FileOperation via UIObject won't work for MTP; log and give up
        logging.error(f"Could not delete {item.Name} from camera")
    except Exception:
        pass
    return False


# ---------------------------------------------------------------------------
# Import engine
# ---------------------------------------------------------------------------

@dataclass
class ImportResult:
    copied: int = 0
    skipped: int = 0
    failed: int = 0
    deleted: int = 0
    errors: list[str] = field(default_factory=list)


def _dest_for_wpd(wf: "wpd_copy.WpdFile", dest_root: str) -> Path:
    d = wf.date or datetime.datetime.today()
    return Path(dest_root) / d.strftime('%Y') / d.strftime('%Y-%m-%d') / wf.name


def _fmt_bytes(n: int) -> str:
    if n >= 1_073_741_824:
        return f"{n / 1_073_741_824:.1f} ГБ"
    if n >= 1_048_576:
        return f"{n / 1_048_576:.0f} МБ"
    if n >= 1024:
        return f"{n / 1024:.0f} КБ"
    return f"{n} Б"


class ImportWorker:
    """
    Background import thread.
    Uses WPD API for direct IStream copy — no Windows system copy dialog.
    """

    def __init__(self, device_name: str, device_path: str, dest_root: str, delete_after: bool,
                 on_progress, on_log, on_done, stop_event: threading.Event):
        self.device_name  = device_name
        self.device_path  = device_path   # Shell path, contains vid_XXXX&pid_YYYY
        self.dest_root    = dest_root
        self.delete_after = delete_after
        self.on_progress  = on_progress
        self.on_log       = on_log
        self.on_done      = on_done
        self.stop_event   = stop_event

    def log(self, msg: str):
        logging.info(msg)
        self.on_log(msg)

    @staticmethod
    def _vid_pid(s: str):
        m = re.search(r'vid_([0-9a-f]{4})&pid_([0-9a-f]{4})', s, re.IGNORECASE)
        return (m.group(1).upper(), m.group(2).upper()) if m else (None, None)

    def run(self):
        import comtypes
        ctypes.windll.ole32.CoInitialize(None)
        result = ImportResult()
        try:
            if not HAS_WPD:
                self.log("ОШИБКА: WPD API недоступен.")
                result.errors.append("WPD not available")
                self.on_done(result)
                return

            # WPD device ID is embedded directly in the Shell path:
            # Shell path = "::{CSIDL_GUID}\{WPD_DEVICE_ID}"
            # WPD device ID = "\\?\usb#vid_...#serial#{interface_guid}"
            wpd_device_id = None
            idx = self.device_path.find('\\\\?\\')
            if idx >= 0:
                wpd_device_id = self.device_path[idx:]
            else:
                # Some Windows versions use single-backslash separator
                m = re.search(r'(\\[?\\].+)', self.device_path)
                if m:
                    wpd_device_id = m.group(1)

            if not wpd_device_id:
                self.log(f"ОШИБКА: не удалось извлечь WPD ID из Shell path: {self.device_path}")
                result.errors.append("Cannot extract WPD device ID from shell path")
                self.on_done(result)
                return

            self.log(f"WPD device ID: {wpd_device_id}")

            with wpd_copy.WpdDevice(wpd_device_id) as dev:
                self.log("Сканирую файлы...")
                files = list(dev.iter_media_files())
                self.log(f"Найдено медиафайлов: {len(files)}")

                if not files:
                    self.log("Нет файлов для импорта.")
                    self.on_done(result)
                    return

                # Pre-scan: separate duplicates, compute total bytes to copy.
                # WPD-reported size can be unreliable (GoPro Hero 5 sometimes returns
                # 4 bytes for large videos). We use it only for the progress estimate;
                # actual verification uses on-disk size after copy.
                files_to_copy = []
                for wf in files:
                    dest = _dest_for_wpd(wf, self.dest_root)
                    if dest.exists() and dest.stat().st_size > 0:
                        self.log(f"Пропущен (уже есть, {dest.stat().st_size:,} б): {wf.name}")
                        result.skipped += 1
                    else:
                        files_to_copy.append(wf)

                if not files_to_copy:
                    self.log("Нет новых файлов для импорта.")
                    self.on_done(result)
                    return

                total_bytes = sum(wf.size for wf in files_to_copy if wf.size > 1024)
                n_copy = len(files_to_copy)
                bytes_done = 0

                # Phase 1: copy all files first.
                # Deleting happens only after all copying is done because GoPro cameras
                # auto-delete LRV/THM companion files when the main MP4 is deleted.
                to_delete = []

                for idx, wf in enumerate(files_to_copy, 1):
                    if self.stop_event.is_set():
                        self.log("Импорт прерван.")
                        break

                    self.on_progress(idx, n_copy, wf.name, bytes_done, total_bytes)
                    dest = _dest_for_wpd(wf, self.dest_root)

                    date_str = wf.date.strftime('%Y-%m-%d') if wf.date else '—'
                    size_str = _fmt_bytes(wf.size) if wf.size > 1024 else "?"
                    self.log(f"Копирую [{date_str}]: {wf.name}  ({size_str})")

                    # Capture current bytes_done for the closure
                    _bd = bytes_done

                    def _pcb(written, _total, _idx=idx, _name=wf.name, _bd=_bd):
                        self.on_progress(_idx, n_copy, _name, _bd + written, total_bytes)

                    written = dev.copy_file(wf, dest.parent,
                                            progress_cb=_pcb,
                                            stop_event=self.stop_event)

                    if written >= 0 and dest.exists():
                        actual = dest.stat().st_size
                        if actual > 0:
                            result.copied += 1
                            bytes_done += actual
                            self.on_progress(idx, n_copy, wf.name, bytes_done, total_bytes)
                            self.log(f"  ✓ {wf.name} ({_fmt_bytes(actual)})")
                            if self.delete_after:
                                to_delete.append(wf)
                        else:
                            result.failed += 1
                            msg = f"ОШИБКА (0 байт): {wf.name}"
                            result.errors.append(msg)
                            self.log(f"  ✗ {msg}")
                            try:
                                dest.unlink(missing_ok=True)
                            except Exception:
                                pass
                    else:
                        result.failed += 1
                        msg = f"ОШИБКА копирования: {wf.name}"
                        result.errors.append(msg)
                        self.log(f"  ✗ {msg}")

                # Phase 2: delete only after all copying is done and not interrupted.
                if to_delete and not self.stop_event.is_set():
                    self.log("Удаляю с камеры...")
                    for wf in to_delete:
                        if dev.delete_file(wf):
                            result.deleted += 1
                            self.log(f"  ✓ Удалён: {wf.name}")
                        else:
                            # Companion files (LRV/THM) may be auto-deleted by camera
                            # when the main MP4 is deleted — treat as success.
                            self.log(f"  ℹ Уже удалён камерой: {wf.name}")

        except Exception as e:
            logging.exception("ImportWorker fatal error")
            result.errors.append(str(e))
            self.log(f"КРИТИЧЕСКАЯ ОШИБКА: {e}")
        finally:
            ctypes.windll.ole32.CoUninitialize()

        self.on_done(result)


# ---------------------------------------------------------------------------
# AutoPlay registry
# ---------------------------------------------------------------------------

_HANDLER_NAME = "GoPro_Import_AutoPlay"
_HANDLER_KEY  = (f"SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Explorer\\"
                 f"AutoplayHandlers\\Handlers\\{_HANDLER_NAME}")

# Registry subkey that tracks which device names we've already registered
_KNOWN_DEVICES_KEY = f"SOFTWARE\\{APP_NAME}\\RegisteredDevices"

# Fallback list of known GoPro MTP device names reported by Windows.
# New models are registered dynamically on first connection.
_KNOWN_GOPRO_DEVICE_NAMES = [
    "HERO5 Black",
    "HERO6 Black",
    "HERO7 Black",
    "HERO7 Silver",
    "HERO7 White",
    "HERO8 Black",
    "HERO9 Black",
    "HERO10 Black",
    "HERO11 Black",
    "HERO11 Black Mini",
    "HERO12 Black",
    "HERO13 Black",
    "GoPro HERO5 Black",
    "GoPro HERO6 Black",
    "GoPro HERO7 Black",
    "GoPro HERO8 Black",
    "GoPro HERO9 Black",
    "GoPro HERO10 Black",
    "GoPro HERO11 Black",
    "GoPro HERO12 Black",
    "GoPro HERO13 Black",
]


def _exe_path() -> str:
    if getattr(sys, 'frozen', False):
        return sys.executable
    return f'"{sys.executable}" "{os.path.abspath(__file__)}"'


def is_autoplay_registered() -> bool:
    try:
        k = winreg.OpenKey(winreg.HKEY_CURRENT_USER, _HANDLER_KEY)
        winreg.CloseKey(k)
        return True
    except FileNotFoundError:
        return False


def _register_device_event(device_name: str):
    """
    Register our handler as the AutoPlay action for a specific device name.
    Windows uses the exact WPD device name as the registry key.
    """
    for suffix in ('', f' ({device_name})'):
        event = f"WPD\\{device_name}{suffix}"
        for reg_subkey in (
            "AutoplayHandlers\\UserChosenExecuteHandlers",
            "AutoplayHandlers\\EventHandlersDefaultSelection",
        ):
            key_path = (f"SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Explorer\\"
                        f"{reg_subkey}\\{event}")
            try:
                k = winreg.CreateKey(winreg.HKEY_CURRENT_USER, key_path)
                winreg.SetValueEx(k, "(Default)", 0, winreg.REG_SZ, _HANDLER_NAME)
                winreg.CloseKey(k)
            except Exception as e:
                logging.debug(f"_register_device_event({event!r}): {e}")


def _get_registered_devices() -> list[str]:
    """Read list of device names we have already registered."""
    try:
        k = winreg.OpenKey(winreg.HKEY_CURRENT_USER, _KNOWN_DEVICES_KEY)
        names = []
        i = 0
        while True:
            try:
                name, _, _ = winreg.EnumValue(k, i)
                names.append(name)
                i += 1
            except OSError:
                break
        winreg.CloseKey(k)
        return names
    except FileNotFoundError:
        return []


def _save_registered_device(device_name: str):
    """Remember that we have registered this device name."""
    try:
        k = winreg.CreateKey(winreg.HKEY_CURRENT_USER, _KNOWN_DEVICES_KEY)
        winreg.SetValueEx(k, device_name, 0, winreg.REG_SZ, "1")
        winreg.CloseKey(k)
    except Exception as e:
        logging.debug(f"_save_registered_device: {e}")


def set_autoplay(enable: bool, extra_device_names: list[str] = None) -> bool:
    if enable:
        try:
            exe = _exe_path()
            k = winreg.CreateKey(winreg.HKEY_CURRENT_USER, _HANDLER_KEY)
            winreg.SetValueEx(k, "Action",      0, winreg.REG_SZ, "Импортировать фото/видео GoPro")
            winreg.SetValueEx(k, "Provider",    0, winreg.REG_SZ, "GoPro Import")
            winreg.SetValueEx(k, "DefaultIcon", 0, winreg.REG_SZ, exe.strip('"') + ",0")
            winreg.SetValueEx(k, "InitCmdLine", 0, winreg.REG_SZ, f"{exe} --autorun")
            winreg.CloseKey(k)

            # Register for all known GoPro device names
            all_names = list(_KNOWN_GOPRO_DEVICE_NAMES)
            if extra_device_names:
                all_names += extra_device_names
            # Also re-register previously seen devices
            all_names += _get_registered_devices()

            for name in dict.fromkeys(all_names):  # deduplicate, preserve order
                _register_device_event(name)
                _save_registered_device(name)

            return True
        except Exception as e:
            logging.error(f"set_autoplay enable: {e}")
            return False
    else:
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, _HANDLER_KEY)
        except FileNotFoundError:
            pass
        except Exception as e:
            logging.error(f"set_autoplay disable: {e}")
            return False
        return True


def autoplay_register_new_device(device_name: str):
    """
    Call this when a new (previously unseen) GoPro model is connected.
    If AutoPlay is enabled, registers the device so future connections trigger auto-import.
    """
    if not is_autoplay_registered():
        return
    already = _get_registered_devices()
    if device_name not in already:
        _register_device_event(device_name)
        _save_registered_device(device_name)
        logging.info(f"Registered new GoPro model for AutoPlay: {device_name!r}")


# ---------------------------------------------------------------------------
# Task Scheduler — надёжный автозапуск при подключении USB/MTP
# ---------------------------------------------------------------------------

_TASK_NAME = "GoPro_Import_AutoStart"
_MUTEX_NAME = "Global\\GoPro_Import_SingleInstance"


def _exe_path_raw() -> str:
    """Return bare path to executable without quotes."""
    if getattr(sys, 'frozen', False):
        return sys.executable
    return os.path.abspath(__file__)


_NO_WINDOW = subprocess.CREATE_NO_WINDOW


def is_task_scheduled() -> bool:
    result = subprocess.run(
        ['schtasks', '/query', '/tn', _TASK_NAME],
        capture_output=True,
        creationflags=_NO_WINDOW,
    )
    return result.returncode == 0


def set_task_scheduled(enable: bool) -> tuple[bool, str]:
    if enable:
        exe = _exe_path_raw()
        # Trigger: WPD-MTPClassDriver EventID=1000 ("Driver started successfully").
        # This event fires every time ANY MTP device (re-)connects or resumes from USB
        # suspend — including every physical plug-in. EventData is empty so we cannot
        # filter by device here; the app checks for GoPro itself and exits silently if
        # another device is connected. MultipleInstancesPolicy=IgnoreNew ensures only
        # one instance runs even if idle-resume fires the event several times per session.
        xml = f"""<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <RegistrationInfo>
    <Description>Автоматический запуск при подключении GoPro (MTP)</Description>
  </RegistrationInfo>
  <Triggers>
    <EventTrigger>
      <Enabled>true</Enabled>
      <Subscription>&lt;QueryList&gt;&lt;Query Id="0" Path="Microsoft-Windows-WPD-MTPClassDriver/Operational"&gt;&lt;Select Path="Microsoft-Windows-WPD-MTPClassDriver/Operational"&gt;*[System[EventID=1000]]&lt;/Select&gt;&lt;/Query&gt;&lt;/QueryList&gt;</Subscription>
      <Delay>PT2S</Delay>
    </EventTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author">
      <LogonType>InteractiveToken</LogonType>
      <RunLevel>LeastPrivilege</RunLevel>
    </Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <ExecutionTimeLimit>PT2H</ExecutionTimeLimit>
    <Priority>7</Priority>
  </Settings>
  <Actions>
    <Exec>
      <Command>{exe}</Command>
      <Arguments>--autorun</Arguments>
    </Exec>
  </Actions>
</Task>"""
        xml_path = Path(tempfile.gettempdir()) / "gopro_import_task.xml"
        xml_path.write_text(xml, encoding='utf-16')
        try:
            result = subprocess.run(
                ['schtasks', '/create', '/tn', _TASK_NAME, '/xml', str(xml_path), '/f'],
                capture_output=True, text=True, encoding='cp866', errors='replace',
                creationflags=_NO_WINDOW,
            )
            return result.returncode == 0, (result.stderr or result.stdout).strip()
        finally:
            xml_path.unlink(missing_ok=True)
    else:
        result = subprocess.run(
            ['schtasks', '/delete', '/tn', _TASK_NAME, '/f'],
            capture_output=True, text=True, encoding='cp866', errors='replace',
            creationflags=_NO_WINDOW,
        )
        return result.returncode == 0, (result.stderr or result.stdout).strip()


# ---------------------------------------------------------------------------
# Single-instance mutex
# ---------------------------------------------------------------------------

_mutex_handle = None


def acquire_single_instance() -> bool:
    """
    Create a named mutex. Returns True if we are the first instance.
    Returns False if another instance is already running.
    """
    global _mutex_handle
    handle = ctypes.windll.kernel32.CreateMutexW(None, True, _MUTEX_NAME)
    err = ctypes.windll.kernel32.GetLastError()
    if err == 183:  # ERROR_ALREADY_EXISTS
        ctypes.windll.kernel32.CloseHandle(handle)
        return False
    _mutex_handle = handle
    return True


def release_single_instance():
    global _mutex_handle
    if _mutex_handle:
        ctypes.windll.kernel32.ReleaseMutex(_mutex_handle)
        ctypes.windll.kernel32.CloseHandle(_mutex_handle)
        _mutex_handle = None


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------

class App(tk.Tk):
    def __init__(self, autorun: bool = False):
        super().__init__()
        self.attributes('-alpha', 0)  # transparent at DWM level — prevents any OS-level flash
        self.withdraw()
        self.update()

        self.title("GoPro Import")
        self.resizable(True, True)
        self.minsize(700, 540)

        self.cfg = load_config()
        self._devices_map: dict[str, str] = {}
        self._worker_thread: Optional[threading.Thread] = None
        self._stop_event = threading.Event()

        self._build_ui()
        self._refresh_devices()
        self._autostart_var.set(is_task_scheduled())

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.update_idletasks()
        self.attributes('-alpha', 1)  # restore opacity before showing

        if autorun:
            self.after(2000, self._autorun_import)
        else:
            self.deiconify()

    # ------------------------------------------------------------------
    def _build_ui(self):
        P = {'padx': 8, 'pady': 4}

        # Source + destination
        src_frame = ttk.LabelFrame(self, text="Источник и назначение")
        src_frame.pack(fill='x', **P)
        src_frame.columnconfigure(1, weight=1)

        ttk.Label(src_frame, text="Устройство:").grid(row=0, column=0, sticky='w', **P)
        self._device_var = tk.StringVar()
        self._device_combo = ttk.Combobox(src_frame, textvariable=self._device_var,
                                          state='readonly', width=48)
        self._device_combo.grid(row=0, column=1, sticky='ew', **P)
        ttk.Button(src_frame, text="↺ Обновить",
                   command=self._refresh_devices).grid(row=0, column=2, **P)

        ttk.Label(src_frame, text="Папка назначения:").grid(row=1, column=0, sticky='w', **P)
        self._dest_var = tk.StringVar(value=self.cfg.get('dest_folder', ''))
        self._dest_var.trace_add('write', lambda *_: self._save_settings())
        ttk.Entry(src_frame, textvariable=self._dest_var).grid(row=1, column=1, sticky='ew', **P)
        ttk.Button(src_frame, text="Выбрать…",
                   command=self._pick_dest).grid(row=1, column=2, **P)

        # Options
        opt_frame = ttk.LabelFrame(self, text="Параметры")
        opt_frame.pack(fill='x', **P)

        self._delete_var = tk.BooleanVar(value=self.cfg.get('delete_after', True))
        self._delete_var.trace_add('write', lambda *_: self._save_settings())
        ttk.Checkbutton(
            opt_frame,
            text="Удалять файлы с камеры после успешного копирования (проверка по размеру)",
            variable=self._delete_var,
        ).pack(anchor='w', **P)

        self._autostart_var = tk.BooleanVar(value=is_task_scheduled())
        ttk.Checkbutton(
            opt_frame,
            text="Запускать автоматически при подключении GoPro (через Планировщик задач)",
            variable=self._autostart_var,
            command=self._toggle_autostart,
        ).pack(anchor='w', **P)

        # Progress
        prog_frame = ttk.LabelFrame(self, text="Прогресс")
        prog_frame.pack(fill='x', **P)
        prog_frame.columnconfigure(0, weight=1)

        self._progress_label = ttk.Label(prog_frame, text="Ожидание...")
        self._progress_label.grid(row=0, column=0, sticky='w', **P)

        self._progress_bar = ttk.Progressbar(prog_frame, mode='determinate')
        self._progress_bar.grid(row=1, column=0, columnspan=2, sticky='ew', padx=8, pady=2)

        # Buttons
        btn_frame = ttk.Frame(self)
        btn_frame.pack(fill='x', **P)

        self._import_btn = ttk.Button(btn_frame, text="▶  Начать импорт",
                                      command=self._start_import)
        self._import_btn.pack(side='left', **P)

        self._stop_btn = ttk.Button(btn_frame, text="⏹  Стоп",
                                    command=self._stop_import, state='disabled')
        self._stop_btn.pack(side='left', **P)

        # Log
        log_frame = ttk.LabelFrame(self, text="Журнал")
        log_frame.pack(fill='both', expand=True, **P)

        self._log_text = tk.Text(log_frame, height=12, state='disabled',
                                 font=('Consolas', 9), wrap='none')
        sb_v = ttk.Scrollbar(log_frame, command=self._log_text.yview)
        sb_h = ttk.Scrollbar(log_frame, orient='horizontal', command=self._log_text.xview)
        self._log_text.configure(yscrollcommand=sb_v.set, xscrollcommand=sb_h.set)

        sb_v.pack(side='right', fill='y')
        sb_h.pack(side='bottom', fill='x')
        self._log_text.pack(fill='both', expand=True)

    # ------------------------------------------------------------------
    def _refresh_devices(self):
        devices = enumerate_mtp_devices()
        self._devices_map = {d['name']: d['path'] for d in devices}
        names = list(self._devices_map.keys())
        self._device_combo['values'] = names

        # Auto-select GoPro if present; otherwise first device
        gopro_names = [d['name'] for d in devices if d['is_gopro']]
        if gopro_names:
            self._device_var.set(gopro_names[0])
            # Register any newly seen GoPro models for AutoPlay
            for gn in gopro_names:
                autoplay_register_new_device(gn)
        elif names:
            self._device_var.set(names[0])
        else:
            self._device_var.set('')

        if gopro_names:
            self._log(f"GoPro: {', '.join(gopro_names)}"
                      + (f"  |  другие устройства: {', '.join(n for n in names if n not in gopro_names)}"
                         if len(names) > len(gopro_names) else ""))
        elif devices:
            self._log(f"Устройства (не GoPro): {', '.join(names)}")
        else:
            self._log("MTP-устройства не найдены. Подключите камеру и нажмите «↺ Обновить».")

    def _pick_dest(self):
        folder = filedialog.askdirectory(initialdir=self._dest_var.get() or str(Path.home()))
        if folder:
            self._dest_var.set(folder)

    def _save_settings(self):
        """Persist current UI settings to config file immediately."""
        dest = self._dest_var.get().strip()
        if dest:
            self.cfg['dest_folder'] = dest
        self.cfg['delete_after'] = self._delete_var.get()
        save_config(self.cfg)

    def _toggle_autostart(self):
        enable = self._autostart_var.get()
        ok, msg = set_task_scheduled(enable)
        if ok:
            self._log(f"Автозапуск {'включён (Планировщик задач)' if enable else 'отключён'}.")
            # Also update AutoPlay for belt-and-suspenders coverage
            current_names = list(self._devices_map.keys())
            set_autoplay(enable, extra_device_names=current_names if enable else None)
        else:
            self._log(f"ОШИБКА при настройке планировщика: {msg or 'неизвестная ошибка'}")
            self._autostart_var.set(not enable)

    # ------------------------------------------------------------------
    def _autorun_import(self):
        """
        Called on --autorun (triggered by Task Scheduler on USB event).
        Window is hidden. First check immediately — if not GoPro, exit at once.
        One extra retry only if something MTP-like is seen (slow driver).
        """
        self._try_autorun(first=True)

    def _try_autorun(self, first: bool = False):
        devices = enumerate_mtp_devices()
        gopro_names = [d['name'] for d in devices if d['is_gopro']]

        if gopro_names:
            # GoPro found — show window
            self._refresh_devices()
            self._device_var.set(gopro_names[0])
            self.attributes('-alpha', 1)
            self.deiconify()
            self.lift()
            self.focus_force()
            self._log(f"Камера подключена: {gopro_names[0]}")
            self._log("Нажмите «▶ Начать импорт».")
        elif first and devices:
            # Some MTP device is visible but name not recognized yet —
            # give driver 5 more seconds to report proper name, then recheck once.
            self.after(5000, self._try_autorun, False)
        else:
            # No GoPro, no MTP at all, or second attempt failed — exit silently.
            self.destroy()

    def _start_import(self):
        device_name = self._device_var.get().strip()
        if not device_name:
            messagebox.showwarning("Нет устройства", "Выберите устройство-источник.")
            return
        device_path = self._devices_map.get(device_name, '')
        if not device_path:
            messagebox.showwarning("Ошибка", "Путь к устройству не найден. Нажмите «↺ Обновить».")
            return

        dest = self._dest_var.get().strip()
        if not dest:
            messagebox.showwarning("Нет папки", "Укажите папку назначения.")
            return

        self._save_settings()

        self._stop_event.clear()
        self._import_btn.config(state='disabled')
        self._stop_btn.config(state='normal')
        self._progress_bar['value'] = 0
        self._progress_label.config(text="Запуск...")
        self._log("=" * 64)
        self._log(f"Импорт из: {device_name}")
        self._log(f"Shell path: {device_path}")
        self._log(f"Назначение: {dest}")

        worker = ImportWorker(
            device_name  = device_name,
            device_path  = device_path,
            dest_root    = dest,
            delete_after = self._delete_var.get(),
            on_progress  = self._on_progress,
            on_log       = self._on_log_thread,
            on_done      = self._on_done,
            stop_event   = self._stop_event,
        )
        self._worker_thread = threading.Thread(target=worker.run, daemon=True)
        self._worker_thread.start()

    def _stop_import(self):
        self._stop_event.set()
        self._stop_btn.config(state='disabled')
        self._log("Остановка...")

    # ------------------------------------------------------------------
    def _on_progress(self, current: int, total: int, filename: str,
                     bytes_done: int = 0, total_bytes: int = 0):
        self.after(0, self._update_progress, current, total, filename,
                   bytes_done, total_bytes)

    def _update_progress(self, current: int, total: int, filename: str,
                         bytes_done: int = 0, total_bytes: int = 0):
        if total_bytes > 0:
            pct = bytes_done / total_bytes * 100
            self._progress_bar['value'] = pct
            size_info = f"  {_fmt_bytes(bytes_done)} / {_fmt_bytes(total_bytes)}  ({pct:.0f}%)"
        elif total > 0:
            self._progress_bar['value'] = current / total * 100
            size_info = ""
        else:
            size_info = ""
        self._progress_label.config(
            text=f"Файл {current}/{total}: {filename}{size_info}"
        )

    def _on_log_thread(self, msg: str):
        self.after(0, self._log, msg)

    def _on_done(self, result: ImportResult):
        self.after(0, self._finish, result)

    def _finish(self, result: ImportResult):
        self._import_btn.config(state='normal')
        self._stop_btn.config(state='disabled')
        self._progress_bar['value'] = 100 if result.failed == 0 and result.copied > 0 else self._progress_bar['value']

        parts = [f"Скопировано: {result.copied}",
                 f"пропущено: {result.skipped}",
                 f"ошибок: {result.failed}"]
        if result.deleted:
            parts.append(f"удалено с камеры: {result.deleted}")
        summary = ", ".join(parts)
        self._progress_label.config(text=f"Готово. {summary}")
        self._log(f"=== Готово. {summary} ===")

        if result.failed == 0:
            messagebox.showinfo("Импорт завершён", f"Импорт завершён успешно.\n\n{summary}")
        else:
            messagebox.showwarning("Импорт завершён с ошибками",
                                   f"{summary}\n\nОшибки:\n" + "\n".join(result.errors[:10]))

    # ------------------------------------------------------------------
    def _log(self, msg: str):
        ts = datetime.datetime.now().strftime('%H:%M:%S')
        line = f"[{ts}] {msg}\n"
        self._log_text.config(state='normal')
        self._log_text.insert('end', line)
        self._log_text.see('end')
        self._log_text.config(state='disabled')

    def _on_close(self):
        if self._worker_thread and self._worker_thread.is_alive():
            if not messagebox.askyesno("Выход", "Идёт импорт. Прервать и выйти?"):
                return
            self._stop_event.set()
            self._worker_thread.join(timeout=3)
        self.destroy()


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def setup_logging():
    LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=str(LOG_PATH),
        level=logging.DEBUG,
        format='%(asctime)s %(levelname)s %(message)s',
        encoding='utf-8',
    )


def main():
    setup_logging()
    autorun = '--autorun' in sys.argv
    # Diagnose WPD status as early as possible
    if wpd_copy is None:
        logging.error("wpd_copy: import failed (wpd_copy is None)")
    elif not wpd_copy.WPD_AVAILABLE:
        logging.error("wpd_copy: WPD_AVAILABLE=False")
    else:
        logging.info("wpd_copy: WPD OK")

    if not HAS_WIN32:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            "Зависимость отсутствует",
            "Требуется библиотека pywin32.\n\n"
            "Установите командой:\n  pip install pywin32\n\n"
            "Затем запустите заново."
        )
        return

    # Single instance: if another copy is already running, exit silently.
    # This prevents N windows when Task Scheduler fires on a USB hub event.
    if not acquire_single_instance():
        logging.info("Already running — exiting duplicate instance.")
        if not autorun:
            # User double-clicked exe while import is running — show message
            root = tk.Tk()
            root.withdraw()
            messagebox.showinfo("GoPro Import", "Приложение уже запущено.")
        return

    # Auto-register Task Scheduler task on first launch
    if not is_task_scheduled():
        ok, msg = set_task_scheduled(True)
        logging.info(f"Auto-registered Task Scheduler task: ok={ok} msg={msg!r}")

    try:
        app = App(autorun=autorun)
        app.mainloop()
    finally:
        release_single_instance()


if __name__ == '__main__':
    main()
