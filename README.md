# GoPro Copier

Утилита для автоматического импорта видеофайлов с камер GoPro по протоколу MTP (Windows Portable Devices) без системного диалога копирования.

*A utility for automatic import of video files from GoPro cameras via MTP (Windows Portable Devices) without the system copy dialog.*

---

## Содержание / Table of Contents

- [Русский](#русский)
- [English](#english)

---

# Русский

## Назначение

Приложение автоматически обнаруживает подключённую GoPro-камеру, копирует медиафайлы в структурированные папки по дате съёмки и при необходимости удаляет файлы с камеры после успешного копирования. Поддерживается запуск по событию подключения USB-устройства через Планировщик задач Windows.

## Возможности

- Обнаружение GoPro-камер по имени устройства (HERO5, HERO8 и др.)
- Копирование через WPD API (Windows Portable Devices) без диалога проводника
- Организация файлов по дате съёмки: `<папка_назначения>/<YYYY>/<YYYY-MM-DD>/<файл>`
- Пропуск дублей — проверка по пути и размеру файла на диске
- Двухфазное удаление: сначала копируются все файлы, затем удаляются (компаньон-файлы LRV/THM удаляются камерой автоматически при удалении MP4)
- Прогресс-бар по объёму данных с отображением текущего/общего размера
- Одиночный экземпляр приложения через Win32 Mutex
- Автозапуск при подключении камеры через Планировщик задач (триггер: EventID 1000 в журнале `WPD-MTPClassDriver/Operational`)
- Регистрация обработчика AutoPlay для автоматического предложения запуска
- Самодостаточный exe (PyInstaller `--onefile --noconsole`)

## Технические детали

### Архитектура

```
gopro_import.py       — GUI (tkinter), логика импорта, планировщик, AutoPlay
wpd_copy.py           — низкоуровневый слой WPD API через comtypes
```

### WPD API и обход ошибки comtypes

Библиотека `comtypes` генерирует Python-обёртки для COM-интерфейсов из `portabledeviceapi.dll` и `portabledevicetypes.dll`. Однако методы с параметрами `[out]` (например, `IPortableDeviceValues::GetStringValue`, `IPortableDeviceResources::GetStream`, `IPortableDeviceContent::Delete`) вызывают ошибку проверки типов в `comtypes`: он отклоняет `POINTER(X)` даже при совпадении типов.

**Решение** — прямые вызовы через таблицу виртуальных функций (vtable) с использованием `ctypes.WINFUNCTYPE` и `c_void_p` в качестве возвращаемого типа (вместо `HRESULT`), что отключает автоматическое поднятие исключений:

```python
FuncType = ctypes.WINFUNCTYPE(
    ctypes.c_long,       # возвращаемый тип — c_long, не HRESULT
    ctypes.c_void_p,     # this
    ctypes.c_void_p,     # REFPROPERTYKEY
    ctypes.POINTER(ctypes.c_void_p),  # LPWSTR* [out]
)
func = FuncType(_vtbl(values_iface)[8])
hr = func(...)
```

### PROPVARIANT для удаления файлов

`IPortableDeviceContent::Delete` принимает коллекцию object ID в виде `IPortableDevicePropVariantCollection`, где каждый элемент — `PROPVARIANT` с типом `VT_LPWSTR` (31). Из-за нестабильности доступа к union-полям через comtypes PROPVARIANT строится вручную как сырой массив байт:

```
Смещение 0:  vt = 31 (VT_LPWSTR)  — 2 байта
Смещение 2:  reserved              — 6 байт
Смещение 8:  pwszVal (указатель)   — 8 байт (x64)
Смещение 16: padding               — 8 байт
```

### Разбор дат

Камеры GoPro возвращают `WPD_OBJECT_DATE_CREATED` (pid=18) в нестандартном формате:

| Модель     | Формат                        | Пример                    |
|------------|-------------------------------|---------------------------|
| HERO8+     | `YYYY/MM/DD:HH:MM:SS.mmm`    | `2026/05/22:14:24:30.000` |
| HERO5      | `YYYYMMDDTHHmmSS[.fff][Z]`   | `20200413T125530.000Z`    |
| Общий ISO  | `YYYY-MM-DDTHH:MM:SS[.fff]`  | `2026-05-22T14:24:30`     |

Функция `_parse_date` нормализует строку (удаляет суффикс `Z` / `±hh:mm`) и перебирает форматы.

### Прогресс копирования

`IStream::Read` вызывается чанками по 256 КБ. После каждого чанка `progress_cb(written, total)` отправляет обновление в GUI через `tk.after(0, ...)`. Прогресс-бар отображает байты, а не файлы, что даёт плавное движение при копировании больших видео.

### Автозапуск

При включении опции «Запускать автоматически» приложение:
1. Создаёт задачу в Планировщике через `schtasks /create /xml` с XML-триггером на EventID 1000 журнала `Microsoft-Windows-WPD-MTPClassDriver/Operational` (задержка 2 с)
2. Записывает обработчик AutoPlay в реестр: `HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\AutoplayHandlers`

Все вызовы `subprocess.run` используют флаг `CREATE_NO_WINDOW` для подавления мигания консоли.

## Сборка

```bash
pip install -r requirements.txt
python -m PyInstaller --onefile --noconsole --name GoPro_Import gopro_import.py
```

Готовый exe: `dist/GoPro_Import.exe`

## Требования

- Windows 10 / 11
- GoPro подключается как MTP-устройство (режим «USB-накопитель» не поддерживается)
- Права обычного пользователя достаточны; UAC запрашивается только при первой регистрации задачи планировщика

## Зависимости

| Пакет        | Назначение                                              |
|--------------|---------------------------------------------------------|
| `pywin32`    | Win32 API: mutex, Shell-перечисление устройств, реестр  |
| `comtypes`   | COM-биндинги для WPD API (`portabledeviceapi.dll`)      |
| `pyinstaller`| Сборка в одиночный exe                                  |

---

# English

## Overview

A Windows desktop application that automatically detects a connected GoPro camera, copies media files into date-organised folders, and optionally deletes files from the camera after successful transfer. Supports automatic launch on USB device connection via Windows Task Scheduler.

## Features

- GoPro camera detection by device name (HERO5, HERO8, etc.)
- File transfer via WPD API (Windows Portable Devices) — no Explorer copy dialog
- Date-based folder layout: `<destination>/<YYYY>/<YYYY-MM-DD>/<file>`
- Duplicate detection by destination path and on-disk file size
- Two-phase delete: all files are copied first, then deleted (GoPro auto-deletes LRV/THM companions when the main MP4 is deleted)
- Byte-based progress bar showing transferred / total size
- Single-instance guard via Win32 Mutex
- Auto-launch on camera connection via Task Scheduler (trigger: EventID 1000 in `WPD-MTPClassDriver/Operational` log)
- AutoPlay handler registration for automatic launch prompt
- Self-contained single exe (PyInstaller `--onefile --noconsole`)

## Technical Details

### Architecture

```
gopro_import.py       — GUI (tkinter), import logic, scheduler, AutoPlay
wpd_copy.py           — low-level WPD API layer via comtypes
```

### WPD API and the comtypes Workaround

`comtypes` generates Python wrappers for COM interfaces from `portabledeviceapi.dll` and `portabledevicetypes.dll`. However, methods with `[out]` parameters — such as `IPortableDeviceValues::GetStringValue`, `IPortableDeviceResources::GetStream`, and `IPortableDeviceContent::Delete` — trigger a type-checking error in comtypes: it rejects `POINTER(X)` arguments even when the type identity check passes.

**Solution** — direct vtable dispatch using `ctypes.WINFUNCTYPE` with `c_void_p` as the return type (instead of `HRESULT`), which disables automatic exception raising:

```python
FuncType = ctypes.WINFUNCTYPE(
    ctypes.c_long,       # return type — c_long, not HRESULT
    ctypes.c_void_p,     # this
    ctypes.c_void_p,     # REFPROPERTYKEY
    ctypes.POINTER(ctypes.c_void_p),  # LPWSTR* [out]
)
func = FuncType(_vtbl(values_iface)[8])
hr = func(...)
```

### PROPVARIANT for File Deletion

`IPortableDeviceContent::Delete` accepts object IDs as an `IPortableDevicePropVariantCollection` where each entry is a `PROPVARIANT` with type `VT_LPWSTR` (31). Due to unreliable access to comtypes union fields, the PROPVARIANT is built manually as a raw byte array:

```
Offset 0:  vt = 31 (VT_LPWSTR)  — 2 bytes
Offset 2:  reserved              — 6 bytes
Offset 8:  pwszVal (pointer)     — 8 bytes (x64)
Offset 16: padding               — 8 bytes
```

### Date Parsing

GoPro cameras return `WPD_OBJECT_DATE_CREATED` (pid=18) in non-standard formats:

| Model      | Format                        | Example                   |
|------------|-------------------------------|---------------------------|
| HERO8+     | `YYYY/MM/DD:HH:MM:SS.mmm`    | `2026/05/22:14:24:30.000` |
| HERO5      | `YYYYMMDDTHHmmSS[.fff][Z]`   | `20200413T125530.000Z`    |
| Generic ISO| `YYYY-MM-DDTHH:MM:SS[.fff]`  | `2026-05-22T14:24:30`     |

`_parse_date` normalises the string (strips `Z` / `±hh:mm` timezone suffix) and tries each format in order.

### Copy Progress

`IStream::Read` is called in 256 KB chunks. After each chunk, `progress_cb(written, total)` dispatches a UI update via `tk.after(0, ...)`. The progress bar tracks bytes rather than file count, producing smooth movement when copying large video files.

### Auto-launch

When the "Launch automatically" option is enabled, the application:
1. Creates a Task Scheduler task via `schtasks /create /xml` with an XML event trigger on EventID 1000 in `Microsoft-Windows-WPD-MTPClassDriver/Operational` (2-second delay)
2. Writes an AutoPlay handler to the registry under `HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\AutoplayHandlers`

All `subprocess.run` calls use the `CREATE_NO_WINDOW` flag to suppress console window flashes.

## Building

```bash
pip install -r requirements.txt
python -m PyInstaller --onefile --noconsole --name GoPro_Import gopro_import.py
```

Output: `dist/GoPro_Import.exe`

## Requirements

- Windows 10 / 11
- GoPro connected in MTP mode (USB mass storage mode is not supported)
- Standard user privileges are sufficient; UAC is only prompted on first Task Scheduler registration

## Dependencies

| Package      | Purpose                                                      |
|--------------|--------------------------------------------------------------|
| `pywin32`    | Win32 API: mutex, Shell device enumeration, registry access  |
| `comtypes`   | COM bindings for WPD API (`portabledeviceapi.dll`)           |
| `pyinstaller`| Single-file executable packaging                             |
