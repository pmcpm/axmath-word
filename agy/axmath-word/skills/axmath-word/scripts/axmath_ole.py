"""AxMath's local OLE-to-TeX backend. Word is not part of this path."""
from contextlib import suppress
import ctypes
from pathlib import Path
import sys
import tempfile
import time

AXMATH_CLSID = "{B18C2BCC-4E79-436A-A2A5-A7F8D25A9A28}"
COMMAND_KEY = r"Software\AxMath\WordCmds"
OLE_NO_SAVE = 1
STORAGE_EXCLUSIVE_READ = 0x10


def clipboard_text(clipboard, com):
    until = time.monotonic() + 1
    while True:
        try:
            clipboard.OpenClipboard()
            break
        except Exception:
            if time.monotonic() >= until:
                raise
            com.PumpWaitingMessages()
            time.sleep(0.025)
    try:
        return clipboard.GetClipboardData(13)
    finally:
        clipboard.CloseClipboard()


def restore_clipboard(com, saved):
    until = time.monotonic() + 1
    while True:
        try:
            com.OleSetClipboard(saved)
            break
        except com.com_error:
            if time.monotonic() >= until:
                raise
            com.PumpWaitingMessages()
            time.sleep(0.04)
    if saved is None:
        return
    while True:
        try:
            com.OleFlushClipboard()
            return
        except com.com_error:
            if time.monotonic() >= until:
                raise
            com.PumpWaitingMessages()
            time.sleep(0.04)


def export_in_worker(objects):
    if sys.platform != "win32":
        raise RuntimeError("AxMath OLE export requires Windows.")
    import pythoncom as com
    import pywintypes
    import win32clipboard as clipboard
    import winreg
    from win32com.axcontrol import axcontrol

    com.OleInitialize()
    original_values = {}
    key = saved = ole = persist = storage = None
    cleanup_warnings = []
    observed_sequence = None
    rows = []
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, COMMAND_KEY, 0,
                             winreg.KEY_READ | winreg.KEY_WRITE)

        def get(name):
            with suppress(FileNotFoundError):
                return winreg.QueryValueEx(key, name)

        def put(name, value):
            winreg.SetValueEx(key, name, 0, winreg.REG_SZ, value)

        for flag in ("ConvertOccupy", "DoVerbOccupy", "AxMathOccupy"):
            value = get(flag)
            if value is not None and value[0] not in ("0", "", 0):
                raise RuntimeError("AxMath reports an active conversion. Finish it before exporting.")
        for name in ("ConvertOccupy", "DoNoWinVerb", "WaitingConvert"):
            original_values[name] = get(name)
        saved = com.OleGetClipboard()
        original_sequence = clipboard.GetClipboardSequenceNumber()
        clsid = pywintypes.IID(AXMATH_CLSID)
        put("ConvertOccupy", "1")
        put("DoNoWinVerb", "1")
        persist = com.CoCreateInstance(clsid, None, com.CLSCTX_LOCAL_SERVER, com.IID_IPersistStorage)
        ole = persist.QueryInterface(axcontrol.IID_IOleObject)
        with tempfile.TemporaryDirectory(prefix="axmath-export-") as directory:
            for index, payload in objects:
                file = Path(directory) / f"{index}.bin"
                file.write_bytes(payload)
                storage = com.StgOpenStorage(str(file), None, STORAGE_EXCLUSIVE_READ)
                if com.ReadClassStg(storage) != clsid:
                    storage = None
                    raise ValueError(f"Equation {index}: unsupported OLE class.")
                persist.Load(storage)
                try:
                    before = clipboard.GetClipboardSequenceNumber()
                    expected = original_sequence if observed_sequence is None else observed_sequence
                    if before != expected:
                        raise RuntimeError("Clipboard changed independently during the AxMath export.")
                    put("DoNoWinVerb", "1")
                    put("WaitingConvert", "0")
                    ole.DoVerb(10, None, None, 0, 0, (0, 0, 0, 0))
                    until = time.monotonic() + 6
                    while time.monotonic() < until:
                        state = get("WaitingConvert")
                        after = clipboard.GetClipboardSequenceNumber()
                        if state and state[0] in ("1", 1) and after != before:
                            observed_sequence = after
                            content = clipboard_text(clipboard, com)
                            if clipboard.GetClipboardSequenceNumber() != after:
                                raise RuntimeError("Clipboard changed while reading AxMath's TeX result.")
                            if not content.strip():
                                raise ValueError(f"Equation {index}: AxMath returned empty TeX.")
                            rows.append(content)
                            break
                        com.PumpWaitingMessages()
                        time.sleep(0.025)
                    else:
                        raise TimeoutError(f"Equation {index}: AxMath did not complete TeX export.")
                finally:
                    try:
                        persist.HandsOffStorage()
                    finally:
                        storage = None
    finally:
        try:
            if ole is not None:
                try:
                    ole.Close(OLE_NO_SAVE)
                except com.com_error as exc:
                    cleanup_warnings.append(f"AxMath returned an error while closing its OLE object: {exc}.")
            ole = persist = storage = None
            if observed_sequence is not None:
                if clipboard.GetClipboardSequenceNumber() == observed_sequence:
                    try:
                        restore_clipboard(com, saved)
                    except com.com_error:
                        cleanup_warnings.append("Windows did not confirm restoring the previous clipboard.")
                else:
                    cleanup_warnings.append("Clipboard changed during export; the newer clipboard was preserved.")
        finally:
            saved = None
            if key is not None:
                for name, value in original_values.items():
                    if value is None:
                        with suppress(FileNotFoundError):
                            winreg.DeleteValue(key, name)
                    else:
                        winreg.SetValueEx(key, name, 0, value[1], value[0])
                key.Close()
            uninitialize = ctypes.WinDLL("ole32").OleUninitialize
            uninitialize.restype = None
            uninitialize()
        if sys.exc_info()[0] is not None:
            for warning in cleanup_warnings:
                print("AxMath: " + warning, file=sys.stderr)
    return rows, cleanup_warnings



def stop_desktop_server(desktop, warnings):
    import win32api
    import win32con
    import win32event
    import win32gui
    import win32process

    processes = set()

    def collect(hwnd, unused):
        processes.add(win32process.GetWindowThreadProcessId(hwnd)[1])
        return True

    win32gui.EnumDesktopWindows(desktop, collect, None)
    access = (win32con.PROCESS_QUERY_INFORMATION | win32con.PROCESS_VM_READ
              | win32con.PROCESS_TERMINATE | win32con.SYNCHRONIZE)
    for pid in processes:
        try:
            process = win32api.OpenProcess(access, False, pid)
        except Exception:
            continue
        try:
            exe = Path(win32process.GetModuleFileNameEx(process, 0)).name.casefold()
            if exe == "axmath.exe" and win32event.WaitForSingleObject(process, 0) == 258:
                win32process.TerminateProcess(process, 0)
                if win32event.WaitForSingleObject(process, 1500) != 0:
                    warnings.append("The private AxMath server had not exited after cleanup.")
        except Exception as exc:
            warnings.append(f"Could not inspect or close a process on the private desktop: {exc}.")
        finally:
            process.Close()


def export_objects(objects):
    """Run OLE and any vendor windows on a private desktop without switching to it."""
    if sys.platform != "win32":
        raise RuntimeError("AxMath OLE export requires Windows.")
    import json
    import os
    import subprocess
    import uuid
    import win32con
    import win32event
    import win32process
    import win32service
    import winreg

    mutex = win32event.CreateMutex(None, False, r"Local\CodexAxMathWord")
    acquired = win32event.WaitForSingleObject(mutex, 0) in (0, 128)
    if not acquired:
        mutex.Close()
        raise RuntimeError("Another axmath-docx export is in progress.")
    warnings = []
    desktop = None
    try:
        with tempfile.TemporaryDirectory(prefix="axmath-ole-") as directory:
            base = Path(directory)
            indexes = []
            for index, payload in objects:
                (base / f"{index}.bin").write_bytes(payload)
                indexes.append(str(index))
            prior = {}
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, COMMAND_KEY) as registry:
                for key in ("ConvertOccupy", "DoNoWinVerb", "WaitingConvert"):
                    try:
                        prior[key] = winreg.QueryValueEx(registry, key)
                    except FileNotFoundError:
                        prior[key] = None
            name = "CodexAxMath_" + uuid.uuid4().hex
            desktop = win32service.CreateDesktop(name, 0, 0x1FF, None)
            startup = win32process.STARTUPINFO()
            startup.lpDesktop = name
            startup.dwFlags = win32con.STARTF_USESHOWWINDOW
            startup.wShowWindow = win32con.SW_HIDE
            command = [sys.executable, str(Path(__file__).resolve()), str(base), *indexes]
            process, thread, _, _ = win32process.CreateProcess(
                sys.executable, subprocess.list2cmdline(command), None, None, False,
                0x08000000, dict(os.environ, PYTHONIOENCODING="utf-8"), str(base), startup,
            )
            thread.Close()
            try:
                timeout = (15 + 8 * len(indexes)) * 1000
                if win32event.WaitForSingleObject(process, timeout) != 0:
                    win32process.TerminateProcess(process, 1)
                    win32event.WaitForSingleObject(process, 1500)
                    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, COMMAND_KEY, 0,
                                        winreg.KEY_SET_VALUE) as registry:
                        for key, old in prior.items():
                            if old is None:
                                with suppress(FileNotFoundError):
                                    winreg.DeleteValue(registry, key)
                            else:
                                winreg.SetValueEx(registry, key, 0, old[1], old[0])
                    raise TimeoutError("Private AxMath export timed out. Clipboard restoration was not confirmed.")
                result_path = base / "result.json"
                if not result_path.is_file():
                    raise RuntimeError("The private AxMath worker exited without a result.")
                result = json.loads(result_path.read_text(encoding="utf-8"))
                if "error" in result:
                    raise RuntimeError(result["error"])
            finally:
                process.Close()
    finally:
        try:
            if desktop is not None:
                try:
                    stop_desktop_server(desktop, warnings)
                finally:
                    desktop.CloseDesktop()
        finally:
            win32event.ReleaseMutex(mutex)
            mutex.Close()
    return result["raw"], result["warnings"] + warnings


def worker(directory, indexes):
    import json

    base = Path(directory)
    try:
        raw, warnings = export_in_worker((index, (base / f"{index}.bin").read_bytes()) for index in indexes)
        result = {"raw": raw, "warnings": warnings}
    except Exception as exc:
        result = {"error": str(exc)}
    (base / "result.json").write_text(json.dumps(result, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    worker(sys.argv[1], [int(index) for index in sys.argv[2:]])
