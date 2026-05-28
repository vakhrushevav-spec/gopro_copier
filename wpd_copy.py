"""
WPD (Windows Portable Devices) file access — no system copy dialog.
Uses comtypes bindings generated from portabledeviceapi.dll.

All IPortableDeviceValues getter methods and IPortableDeviceResources::GetStream
use raw vtable calls to bypass a comtypes paramflags type-check quirk where
ctypes rejects POINTER(X) instances when [out] params are present, even when the
type identity check returns True.
"""

import sys
import comtypes
import comtypes.client
import comtypes.gen
import ctypes
from comtypes import IUnknown, GUID, HRESULT, COMMETHOD, POINTER
from pathlib import Path
import datetime
import logging
from dataclasses import dataclass
from typing import Optional, Iterator, Callable

# ---------------------------------------------------------------------------
# Load WPD type libraries
# ---------------------------------------------------------------------------

def _ensure_wpd():
    import traceback as _tb
    from pathlib import Path as _Path
    import tempfile as _tmp
    _diag = _Path(_tmp.gettempdir()) / 'gopro_wpd_diag.txt'
    try:
        import os as _os
        _gen_cache = _Path(_os.environ.get('LOCALAPPDATA', _tmp.gettempdir())) / 'comtypes_gen'
        _gen_cache.mkdir(parents=True, exist_ok=True)
        comtypes.client.gen_dir = str(_gen_cache)

        comtypes.client.GetModule("portabledeviceapi.dll")
        comtypes.client.GetModule("portabledevicetypes.dll")
        _diag.write_text(f"OK gen_dir={_gen_cache}\nfrozen={getattr(sys,'frozen',False)}\n")
        return True
    except Exception as e:
        _diag.write_text(f"FAILED: {e}\n{_tb.format_exc()}\nfrozen={getattr(sys,'frozen',False)}\n")
        logging.warning(f"WPD init failed: {e}")
        return False

WPD_AVAILABLE = _ensure_wpd()

if WPD_AVAILABLE:
    try:
        from comtypes.gen import PortableDeviceApiLib   as _api
        from comtypes.gen import PortableDeviceTypesLib as _types
    except Exception as _e:
        import traceback as _tb, tempfile as _tmp
        _diag2 = Path(_tmp.gettempdir()) / 'gopro_wpd_diag2.txt'
        _diag2.write_text(
            f"GEN IMPORT FAILED: {_e}\n{_tb.format_exc()}\n"
            f"sys.path:\n" + "\n".join(sys.path) + "\n"
        )
        WPD_AVAILABLE = False

# ---------------------------------------------------------------------------
# PROPERTYKEY helper
# ---------------------------------------------------------------------------

def _make_key(guid_str: str, pid: int):
    """Create _tagpropertykey using TypesLib type (works with keys.Add and vtable calls)."""
    pk = _types._tagpropertykey()
    pk.fmtid = GUID(guid_str)
    pk.pid   = pid
    return pk

_PROPS = "{EF6B490D-5CD8-437A-AFFC-DA8B60EE4A3C}"
_RES   = "{E81E79BE-34F0-41BF-B53F-F1A06AE87842}"

WPD_OBJECT_ID                 = _make_key(_PROPS, 2)
WPD_OBJECT_PARENT_ID          = _make_key(_PROPS, 3)
WPD_OBJECT_NAME               = _make_key(_PROPS, 4)
WPD_OBJECT_SIZE               = _make_key(_PROPS, 11)
WPD_OBJECT_ORIGINAL_FILE_NAME = _make_key(_PROPS, 12)
WPD_OBJECT_DATE_CREATED       = _make_key(_PROPS, 18)
WPD_OBJECT_DATE_MODIFIED      = _make_key(_PROPS, 19)

# WPD_RESOURCE_DEFAULT — used with IPortableDeviceResources::GetStream
# Same layout as TypesLib key; raw vtable call uses ctypes.addressof, so type doesn't matter.
WPD_RESOURCE_DEFAULT = _make_key(_RES, 0)

STGM_READ                           = 0
PORTABLE_DEVICE_DELETE_NO_RECURSION = 0

MEDIA_EXTENSIONS = frozenset({'.mp4', '.jpg', '.jpeg', '.gpr', '.lrv', '.thm'})

# ---------------------------------------------------------------------------
# Raw vtable helpers
#
# comtypes has a bug/quirk: for COM methods that have [out] parameters,
# ctypes paramflags type-checking rejects POINTER(_tagpropertykey) arguments
# even when the Python type identity check (is) returns True.
#
# Fix: call the method via raw vtable with c_void_p for the key argument,
# bypassing all comtypes type machinery.
# Use c_long (not HRESULT) as return type to prevent ctypes auto-raising.
# ---------------------------------------------------------------------------

def _vtbl(com_iface):
    """Return the vtable as POINTER(c_void_p) from a comtypes interface object."""
    return ctypes.cast(
        ctypes.cast(com_iface, ctypes.POINTER(ctypes.c_void_p))[0],
        ctypes.POINTER(ctypes.c_void_p)
    )


def _get_str(values_iface, key_struct) -> Optional[str]:
    """IPortableDeviceValues::GetStringValue — vtable index 8."""
    FuncType = ctypes.WINFUNCTYPE(
        ctypes.c_long,
        ctypes.c_void_p,                   # this
        ctypes.c_void_p,                   # REFPROPERTYKEY
        ctypes.POINTER(ctypes.c_void_p),   # LPWSTR*
    )
    out = ctypes.c_void_p()
    hr  = FuncType(_vtbl(values_iface)[8])(
        ctypes.cast(values_iface, ctypes.c_void_p),
        ctypes.cast(ctypes.addressof(key_struct), ctypes.c_void_p),
        ctypes.byref(out),
    )
    logging.debug(f"_get_str pid={key_struct.pid} hr=0x{hr & 0xFFFFFFFF:08X} out={out.value}")
    if hr >= 0 and out.value:
        s = ctypes.wstring_at(out.value)
        ctypes.windll.ole32.CoTaskMemFree(out)
        return s
    return None


def _get_u64(values_iface, key_struct) -> int:
    """IPortableDeviceValues::GetUnsignedLargeIntegerValue — vtable index 14."""
    FuncType = ctypes.WINFUNCTYPE(
        ctypes.c_long,
        ctypes.c_void_p,
        ctypes.c_void_p,
        ctypes.POINTER(ctypes.c_ulonglong),
    )
    out = ctypes.c_ulonglong(0)
    hr  = FuncType(_vtbl(values_iface)[14])(
        ctypes.cast(values_iface, ctypes.c_void_p),
        ctypes.cast(ctypes.addressof(key_struct), ctypes.c_void_p),
        ctypes.byref(out),
    )
    return int(out.value) if hr >= 0 else 0


def _parse_date(s: Optional[str]) -> Optional[datetime.datetime]:
    if not s:
        return None
    s = s.strip()
    # Strip timezone suffix (Z or ±hh:mm)
    if s.endswith('Z') or s.endswith('z'):
        s = s[:-1]
    elif len(s) > 6 and s[-6] in ('+', '-') and s[-3] == ':':
        s = s[:-6]
    for fmt in (
        "%Y/%m/%d:%H:%M:%S.%f",
        "%Y/%m/%d:%H:%M:%S",
        "%Y%m%dT%H%M%S.%f",
        "%Y%m%dT%H%M%S",
        "%Y-%m-%dT%H:%M:%S.%f",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%d %H:%M:%S",
    ):
        try:
            return datetime.datetime.strptime(s, fmt)
        except ValueError:
            continue
    try:
        return datetime.datetime.fromisoformat(s[:19])
    except Exception:
        return None

# ---------------------------------------------------------------------------
# Device enumeration
# ---------------------------------------------------------------------------

@dataclass
class WpdDeviceInfo:
    device_id: str
    name: str


def list_wpd_devices() -> list[WpdDeviceInfo]:
    """List all connected WPD/MTP devices."""
    if not WPD_AVAILABLE:
        return []
    result = []
    try:
        mgr: _api.IPortableDeviceManager = comtypes.client.CreateObject(
            _api.PortableDeviceManager, interface=_api.IPortableDeviceManager
        )
        count = ctypes.c_ulong(0)
        mgr.GetDevices(None, count)
        if count.value == 0:
            return result
        ids = (ctypes.c_wchar_p * count.value)()
        mgr.GetDevices(ids, count)
        for dev_id in ids:
            if not dev_id:
                continue
            try:
                nlen  = ctypes.c_ulong(256)
                nbuf  = ctypes.create_unicode_buffer(256)
                mgr.GetDeviceFriendlyName(dev_id, nbuf, nlen)
                name = nbuf.value
            except Exception:
                name = dev_id
            result.append(WpdDeviceInfo(device_id=dev_id, name=name))
    except Exception as e:
        logging.warning(f"list_wpd_devices: {e}")
    return result


def find_wpd_device_by_name(name_fragment: str) -> Optional[WpdDeviceInfo]:
    """Return first WPD device whose name contains name_fragment (case-insensitive)."""
    frag = name_fragment.lower()
    for d in list_wpd_devices():
        if frag in d.name.lower():
            return d
    return None

# ---------------------------------------------------------------------------
# File descriptor
# ---------------------------------------------------------------------------

@dataclass
class WpdFile:
    object_id: str
    name:      str
    size:      int
    date:      Optional[datetime.datetime]

# ---------------------------------------------------------------------------
# Device session
# ---------------------------------------------------------------------------

class WpdDevice:
    """
    Open WPD device session.
    Usage:
        with WpdDevice(device_id) as dev:
            for f in dev.iter_media_files():
                dev.copy_file(f, dest_dir)
    """

    def __init__(self, device_id: str):
        self._id      = device_id
        self._device  = None
        self._content = None

    def __enter__(self):
        self._open()
        return self

    def __exit__(self, *_):
        self._close()

    # ------------------------------------------------------------------
    def _open(self):
        self._device = comtypes.client.CreateObject(
            _api.PortableDevice, interface=_api.IPortableDevice
        )
        client_info = comtypes.client.CreateObject(
            _types.PortableDeviceValues, interface=_types.IPortableDeviceValues
        )
        self._device.Open(self._id, client_info)
        self._content = self._device.Content()

    def _close(self):
        try:
            if self._device:
                self._device.Close()
        except Exception:
            pass
        self._device  = None
        self._content = None

    # ------------------------------------------------------------------
    def _enum_children(self, parent_id: str) -> list[str]:
        ids = []
        try:
            enum = self._content.EnumObjects(0, parent_id, None)
            while True:
                try:
                    obj_id, fetched = enum.Next(1, 0)
                    if not fetched or not obj_id:
                        break
                    ids.append(obj_id)
                except comtypes.COMError:
                    break
        except Exception as e:
            logging.debug(f"_enum_children({parent_id}): {e}")
        return ids

    def _props_for(self, object_id: str):
        """Return IPortableDeviceValues for an object, or None."""
        try:
            props = self._content.Properties()
            keys  = comtypes.client.CreateObject(
                _types.PortableDeviceKeyCollection,
                interface=_types.IPortableDeviceKeyCollection,
            )
            for k in (WPD_OBJECT_ID, WPD_OBJECT_NAME, WPD_OBJECT_ORIGINAL_FILE_NAME,
                      WPD_OBJECT_SIZE, WPD_OBJECT_DATE_CREATED, WPD_OBJECT_DATE_MODIFIED):
                try:
                    keys.Add(ctypes.pointer(k))
                except Exception as e:
                    logging.debug(f"keys.Add pid={k.pid}: {e}")
            return props.GetValues(object_id, keys)
        except Exception as e:
            logging.debug(f"_props_for({object_id}): {e}")
            return None

    # ------------------------------------------------------------------
    def iter_media_files(self, parent_id: str = "DEVICE") -> Iterator[WpdFile]:
        """Recursively yield WpdFile for every media file on device."""
        for oid in self._enum_children(parent_id):
            values = self._props_for(oid)
            if values is None:
                yield from self.iter_media_files(oid)
                continue

            name = (_get_str(values, WPD_OBJECT_ORIGINAL_FILE_NAME)
                    or _get_str(values, WPD_OBJECT_NAME)
                    or "")
            ext  = Path(name).suffix.lower()
            logging.debug(f"iter_media: oid={oid!r} name={name!r} ext={ext!r}")

            if ext in MEDIA_EXTENSIONS:
                size = _get_u64(values, WPD_OBJECT_SIZE)
                date_raw = (_get_str(values, WPD_OBJECT_DATE_CREATED)
                            or _get_str(values, WPD_OBJECT_DATE_MODIFIED))
                logging.debug(f"iter_media: date_raw={date_raw!r}")
                date = _parse_date(date_raw)
                yield WpdFile(object_id=oid, name=name, size=size, date=date)
            else:
                yield from self.iter_media_files(oid)

    # ------------------------------------------------------------------
    def copy_file(self, wpd_file: WpdFile, dest_dir: Path,
                  progress_cb: Optional[Callable[[int, int], None]] = None,
                  stop_event=None) -> int:
        """
        Copy one file from device to dest_dir via IStream — no system dialog.
        progress_cb(bytes_written, total_bytes) called each chunk.
        Returns bytes written (>= 0), or -1 on error.
        """
        dest_dir.mkdir(parents=True, exist_ok=True)
        dest_path = dest_dir / wpd_file.name
        CHUNK = 256 * 1024  # 256 KB

        # Raw vtable caller for IPortableDeviceResources::GetStream — vtable[5]
        # Signature: HRESULT(this, LPWSTR, REFPROPERTYKEY, DWORD, DWORD*, IStream**)
        def _raw_get_stream(resources, obj_id_str, key_struct):
            FuncType = ctypes.WINFUNCTYPE(
                ctypes.c_long,
                ctypes.c_void_p,                 # this
                ctypes.c_wchar_p,                # pszObjectID
                ctypes.c_void_p,                 # REFPROPERTYKEY
                ctypes.c_ulong,                  # dwMode
                ctypes.POINTER(ctypes.c_ulong),  # pdwOptimalBufferSize [in,out]
                ctypes.POINTER(ctypes.c_void_p), # ppStream [out]
            )
            buf_size = ctypes.c_ulong(CHUNK)
            stream   = ctypes.c_void_p()
            hr = FuncType(_vtbl(resources)[5])(
                ctypes.cast(resources, ctypes.c_void_p),
                obj_id_str,
                ctypes.cast(ctypes.addressof(key_struct), ctypes.c_void_p),
                STGM_READ,
                ctypes.byref(buf_size),
                ctypes.byref(stream),
            )
            if hr < 0:
                raise OSError(f"GetStream HRESULT=0x{hr & 0xFFFFFFFF:08X}")
            return stream.value, int(buf_size.value)

        # Raw vtable caller for ISequentialStream::Read — vtable[3]
        def _raw_read(stream_ptr_int, buf, size):
            raw  = ctypes.c_void_p(stream_ptr_int)
            vtbl = ctypes.cast(
                ctypes.cast(raw, ctypes.POINTER(ctypes.c_void_p))[0],
                ctypes.POINTER(ctypes.c_void_p)
            )
            FuncType = ctypes.WINFUNCTYPE(
                ctypes.c_long,
                ctypes.c_void_p,
                ctypes.c_void_p,
                ctypes.c_ulong,
                ctypes.POINTER(ctypes.c_ulong),
            )
            n_read = ctypes.c_ulong(0)
            FuncType(vtbl[3])(
                stream_ptr_int,
                ctypes.cast(buf, ctypes.c_void_p),
                size,
                ctypes.byref(n_read),
            )
            return int(n_read.value)

        stream_ptr = None
        try:
            resources = self._content.Transfer()
            stream_ptr, opt_buf = _raw_get_stream(resources, wpd_file.object_id, WPD_RESOURCE_DEFAULT)
            chunk   = max(opt_buf, CHUNK)
            buf     = (ctypes.c_char * chunk)()
            written = 0

            with open(dest_path, "wb") as fout:
                while True:
                    if stop_event and stop_event.is_set():
                        break
                    n = _raw_read(stream_ptr, buf, chunk)
                    if n == 0:
                        break
                    fout.write(bytes(buf)[:n])
                    written += n
                    if progress_cb:
                        progress_cb(written, wpd_file.size or written)

            return written

        except Exception as e:
            logging.error(f"copy_file({wpd_file.name!r}): {e}")
            try:
                dest_path.unlink(missing_ok=True)
            except Exception:
                pass
            return -1
        finally:
            if stream_ptr:
                try:
                    # IUnknown::Release — vtable[2]
                    raw  = ctypes.c_void_p(stream_ptr)
                    vtbl = ctypes.cast(
                        ctypes.cast(raw, ctypes.POINTER(ctypes.c_void_p))[0],
                        ctypes.POINTER(ctypes.c_void_p)
                    )
                    ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)(vtbl[2])(stream_ptr)
                except Exception:
                    pass

    # ------------------------------------------------------------------
    def delete_file(self, wpd_file: WpdFile) -> bool:
        """Delete a file object from the device."""
        try:
            col = comtypes.client.CreateObject(
                _types.PortableDevicePropVariantCollection,
                interface=_types.IPortableDevicePropVariantCollection,
            )

            # Build PROPVARIANT(VT_LPWSTR=31) as raw bytes to avoid comtypes union issues.
            # x64 layout: vt(2)+reserved(6)+pwszVal ptr(8)+pad(8) = 24 bytes.
            obj_buf = ctypes.create_unicode_buffer(wpd_file.object_id)
            pv_size = max(24, ctypes.sizeof(_api.tag_inner_PROPVARIANT))
            pv_raw  = (ctypes.c_byte * pv_size)()
            # vt = VT_LPWSTR at offset 0
            ctypes.cast(pv_raw, ctypes.POINTER(ctypes.c_ushort))[0] = 31
            # pwszVal pointer at offset 8
            ptr_val = ctypes.c_void_p(ctypes.addressof(obj_buf))
            ctypes.memmove(ctypes.addressof(pv_raw) + 8,
                           ctypes.addressof(ptr_val),
                           ctypes.sizeof(ctypes.c_void_p))

            # IPortableDevicePropVariantCollection::Add — vtable[5]
            AddFT = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p)
            hr = AddFT(_vtbl(col)[5])(
                ctypes.cast(col, ctypes.c_void_p),
                ctypes.addressof(pv_raw),
            )
            if hr < 0:
                logging.error(f"delete_file col.Add HRESULT=0x{hr & 0xFFFFFFFF:08X} ({wpd_file.name!r})")
                return False

            # IPortableDeviceContent::Delete — vtable[8]
            # Signature: HRESULT(this, dwOptions, pObjectIDs, ppResults)
            DelFT = ctypes.WINFUNCTYPE(
                ctypes.c_long,
                ctypes.c_void_p,                  # this
                ctypes.c_ulong,                    # dwOptions
                ctypes.c_void_p,                   # pObjectIDs (IPortableDevicePropVariantCollection*)
                ctypes.POINTER(ctypes.c_void_p),   # ppResults (optional [out])
            )
            results = ctypes.c_void_p()
            hr = DelFT(_vtbl(self._content)[8])(
                ctypes.cast(self._content, ctypes.c_void_p),
                PORTABLE_DEVICE_DELETE_NO_RECURSION,
                ctypes.cast(col, ctypes.c_void_p),
                ctypes.byref(results),
            )
            if hr < 0:
                logging.error(f"delete_file Delete HRESULT=0x{hr & 0xFFFFFFFF:08X} ({wpd_file.name!r})")
                return False
            return True
        except Exception as e:
            logging.error(f"delete_file({wpd_file.name!r}): {e}")
            return False
