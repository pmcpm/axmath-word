"""Generate and export AxMath OLE objects on a private Windows desktop."""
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


def read_command(key, name):
    import winreg

    with suppress(FileNotFoundError):
        return winreg.QueryValueEx(key, name)


def put_command(key, name, value):
    import winreg

    winreg.SetValueEx(key, name, 0, winreg.REG_SZ, value)


def begin_commands(key, directory):
    import json

    for flag in ("ConvertOccupy", "DoVerbOccupy", "AxMathOccupy"):
        value = read_command(key, flag)
        if value is not None and value[0] not in ("0", "", 0):
            raise RuntimeError("AxMath reports an active conversion. Try again after that conversion ends.")
    names = ("DoNoWinVerb", "WaitingConvert", "DocEnvSize", "ConvertOccupy")
    original = {name: read_command(key, name) for name in names}
    # A complete journal is on disk before changing any registry values.
    (directory / "commands.json").write_text(json.dumps(original), encoding="utf-8")
    put_command(key, "ConvertOccupy", "1")
    put_command(key, "DoNoWinVerb", "1")


def restore_commands(directory):
    import json
    import winreg

    journal = directory / "commands.json"
    if not journal.is_file():
        return
    originals = json.loads(journal.read_text(encoding="utf-8"))
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, COMMAND_KEY, 0, winreg.KEY_SET_VALUE) as key:
        for name, old in originals.items():
            if old is None:
                with suppress(FileNotFoundError):
                    winreg.DeleteValue(key, name)
            else:
                winreg.SetValueEx(key, name, 0, old[1], old[0])




def export_in_worker(objects, directory):
    if sys.platform != "win32":
        raise RuntimeError("AxMath OLE export requires Windows.")
    import pythoncom as com
    import pywintypes
    import win32clipboard as clipboard
    import winreg
    from win32com.axcontrol import axcontrol

    com.OleInitialize()
    key = saved = ole = persist = storage = None
    cleanup_warnings = []
    observed_sequence = None
    rows = []
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, COMMAND_KEY, 0,
                             winreg.KEY_READ | winreg.KEY_WRITE)

        saved = com.OleGetClipboard()
        original_sequence = clipboard.GetClipboardSequenceNumber()
        clsid = pywintypes.IID(AXMATH_CLSID)
        begin_commands(key, directory)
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
                    put_command(key, "DoNoWinVerb", "1")
                    put_command(key, "WaitingConvert", "0")
                    ole.DoVerb(10, None, None, 0, 0, (0, 0, 0, 0))
                    until = time.monotonic() + 6
                    while time.monotonic() < until:
                        state = read_command(key, "WaitingConvert")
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
                key.Close()
            uninitialize = ctypes.WinDLL("ole32").OleUninitialize
            uninitialize.restype = None
            uninitialize()
        if sys.exc_info()[0] is not None:
            for warning in cleanup_warnings:
                print("AxMath: " + warning, file=sys.stderr)
    return rows, cleanup_warnings



def clipboard_put(clipboard, com, expected, text):
    deadline = time.monotonic() + 1
    while True:
        try:
            clipboard.OpenClipboard()
            break
        except Exception:
            if time.monotonic() >= deadline:
                raise
            com.PumpWaitingMessages()
            time.sleep(0.025)
    try:
        if clipboard.GetClipboardSequenceNumber() != expected:
            raise RuntimeError("Clipboard changed during AxMath conversion.")
        clipboard.EmptyClipboard()
        clipboard.SetClipboardText(text, 13)
    finally:
        clipboard.CloseClipboard()
    return clipboard.GetClipboardSequenceNumber()


def generate_in_worker(directory, formulas):
    import pythoncom as com
    import win32clipboard as clipboard
    import winreg
    from win32com.client import DispatchEx

    com.OleInitialize()
    saved = application = document = shape = None
    observed = original = None
    warnings = []
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\AxMath") as root:
            blank = Path(winreg.QueryValueEx(root, "")[0]) / "User" / "AMObj.afx"
        if not blank.is_file():
            raise FileNotFoundError("The installed AxMath blank object AMObj.afx is missing.")
        saved = com.OleGetClipboard()
        original = clipboard.GetClipboardSequenceNumber()
        candidate = DispatchEx("Word.Application")
        if candidate.Visible or candidate.Documents.Count:
            raise RuntimeError("Word did not provide an empty private instance.")
        application = candidate
        application.DisplayAlerts = 0
        application.AutomationSecurity = 3
        document = application.Documents.Add(Visible=False)
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, COMMAND_KEY, 0,
                            winreg.KEY_READ | winreg.KEY_WRITE) as key:
            begin_commands(key, directory)
            for ordinal, formula in reversed(list(enumerate(formulas, 1))):
                if ordinal < len(formulas):
                    document.Range(0, 0).InsertBefore("\r")
                position = document.Range(0, 0)
                position.Font.Size = formula["font_pt"]
                shape = document.InlineShapes.AddOLEObject(
                    ClassType="Equation.AxMath", FileName=str(blank), LinkToFile=False,
                    DisplayAsIcon=False, Range=position,
                )
                if shape.OLEFormat.ProgID != "Equation.AxMath" or shape.Range.Start != 0:
                    raise RuntimeError(f"New formula {ordinal}: Word could not place the AxMath object.")
                delimiter = "$" if formula["inline"] else "$$"
                input_tex = delimiter + formula["tex"] + delimiter
                observed = clipboard_put(clipboard, com, original if observed is None else observed, input_tex)
                put_command(key, "DoNoWinVerb", "1")
                put_command(key, "WaitingConvert", "0")
                put_command(key, "DocEnvSize", format(formula["font_pt"], "g"))
                shape.OLEFormat.DoVerb(11)
                until = time.monotonic() + 8
                while True:
                    status = read_command(key, "WaitingConvert")
                    if status and status[0] in ("1", 1):
                        break
                    if time.monotonic() >= until:
                        raise TimeoutError(f"New formula {ordinal}: AxMath did not finish converting TeX.")
                    com.PumpWaitingMessages()
                    time.sleep(0.025)
                sequence = clipboard.GetClipboardSequenceNumber()
                if sequence != observed:
                    if (clipboard_text(clipboard, com) != input_tex
                            or clipboard.GetClipboardSequenceNumber() != sequence):
                        raise RuntimeError(f"New formula {ordinal}: the clipboard changed during conversion.")
                    observed = sequence
            if document.InlineShapes.Count != len(formulas):
                raise RuntimeError("The generated Word document does not contain every requested formula.")
            document.SaveAs2(str(directory / "donor.docx"), 16)
    finally:
        try:
            shape = None
            if document is not None:
                try:
                    document.Close(False)
                except com.com_error as exc:
                    warnings.append(f"Word could not close the private donor cleanly: {exc}.")
            if application is not None:
                try:
                    application.Quit(False)
                except com.com_error as exc:
                    warnings.append(f"Word could not quit cleanly: {exc}.")
            if observed is not None:
                if clipboard.GetClipboardSequenceNumber() == observed:
                    try:
                        restore_clipboard(com, saved)
                    except com.com_error:
                        warnings.append("Windows did not confirm restoring the previous clipboard.")
                else:
                    warnings.append("Clipboard changed during conversion; the newer contents were preserved.")
        finally:
            saved = application = document = None
            uninitialize = ctypes.WinDLL("ole32").OleUninitialize
            uninitialize.restype = None
            uninitialize()
    return warnings




def stop_desktop_server(desktop, warnings):
    import win32api
    import win32con
    import win32event
    from ctypes import wintypes
    import win32process

    processes = set()

    callback_type = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    @callback_type
    def collect(hwnd, unused):
        processes.add(win32process.GetWindowThreadProcessId(hwnd)[1])
        return True

    enum = ctypes.WinDLL("user32", use_last_error=True).EnumDesktopWindows
    enum.argtypes = (wintypes.HANDLE, callback_type, wintypes.LPARAM)
    enum.restype = wintypes.BOOL
    ctypes.set_last_error(0)
    if not enum(int(desktop), collect, 0) and ctypes.get_last_error():
        warnings.append(f"Could not enumerate the private desktop: Windows error {ctypes.get_last_error()}.")
    access = (win32con.PROCESS_QUERY_INFORMATION | win32con.PROCESS_VM_READ
              | win32con.PROCESS_TERMINATE | win32con.SYNCHRONIZE)
    for pid in processes:
        try:
            process = win32api.OpenProcess(access, False, pid)
        except Exception:
            continue
        try:
            exe = Path(win32process.GetModuleFileNameEx(process, 0)).name.casefold()
            if exe in {"axmath.exe", "winword.exe"} and win32event.WaitForSingleObject(process, 0) == 258:
                win32process.TerminateProcess(process, 0)
                if win32event.WaitForSingleObject(process, 1500) != 0:
                    warnings.append("A private Word or AxMath process had not exited after cleanup.")
        except Exception as exc:
            warnings.append(f"Could not inspect or close a process on the private desktop: {exc}.")
        finally:
            process.Close()


def run_private_worker(operation, items):
    """Run one AxMath batch on a private desktop and reclaim its vendor state."""
    if sys.platform != "win32":
        raise RuntimeError("AxMath OLE automation requires Windows.")
    import json
    import os
    import subprocess
    import uuid
    import pywintypes
    import win32con
    import win32event
    import win32process
    import win32service

    mutex = win32event.CreateMutex(None, False, r"Local\CodexAxMathWord")
    acquired = win32event.WaitForSingleObject(mutex, 0) in (0, 128)
    if not acquired:
        mutex.Close()
        raise RuntimeError("Another axmath-word operation is in progress.")
    warnings = []
    try:
        with tempfile.TemporaryDirectory(prefix="axmath-ole-") as directory:
            base = Path(directory)
            if operation == "export":
                indexes = []
                for index, payload in items:
                    (base / f"{index}.bin").write_bytes(payload)
                    indexes.append(index)
                request = indexes
            else:
                request = items
            (base / "request.json").write_text(json.dumps(request, ensure_ascii=False), encoding="utf-8")
            name = "CodexAxMath_" + uuid.uuid4().hex
            try:
                desktop = win32service.CreateDesktop(name, 0, 0x1FF, None)
            except pywintypes.error as exc:
                raise RuntimeError("Windows denied creation of a private AxMath desktop.") from exc
            process = None
            try:
                startup = win32process.STARTUPINFO()
                startup.lpDesktop = name
                startup.dwFlags = win32con.STARTF_USESHOWWINDOW
                startup.wShowWindow = win32con.SW_HIDE
                command = [sys.executable, str(Path(__file__).resolve()), str(base), operation]
                try:
                    process, thread, _, _ = win32process.CreateProcess(
                        sys.executable, subprocess.list2cmdline(command), None, None, False,
                        0x08000000, dict(os.environ, PYTHONIOENCODING="utf-8"), str(base), startup,
                    )
                except pywintypes.error as exc:
                    raise RuntimeError("Windows could not launch the private AxMath worker.") from exc
                thread.Close()
                timeout = (30 + 10 * len(items)) * 1000
                if win32event.WaitForSingleObject(process, timeout) != 0:
                    raise TimeoutError("Private AxMath worker timed out. Clipboard restoration was not confirmed.")
                result_path = base / "result.json"
                if not result_path.is_file():
                    exit_code = win32process.GetExitCodeProcess(process)
                    log = base / "worker.log"
                    trace = log.read_text(encoding="utf-8", errors="replace").strip() if log.is_file() else ""
                    detail = f" {trace}" if trace else ""
                    raise RuntimeError(f"The private AxMath worker exited without a result (0x{exit_code:08X}). "
                                       f"Clipboard restoration was not confirmed.{detail}")
                result = json.loads(result_path.read_text(encoding="utf-8"))
                if "error" in result:
                    raise RuntimeError(result["error"])
                payload = (base / "donor.docx").read_bytes() if operation == "generate" else result["raw"]
            finally:
                try:
                    if process is not None:
                        try:
                            if win32event.WaitForSingleObject(process, 0) == 258:
                                win32process.TerminateProcess(process, 1)
                                win32event.WaitForSingleObject(process, 1500)
                        finally:
                            process.Close()
                finally:
                    try:
                        stop_desktop_server(desktop, warnings)
                    finally:
                        try:
                            desktop.CloseDesktop()
                        finally:
                            restore_commands(base)
    finally:
        win32event.ReleaseMutex(mutex)
        mutex.Close()
    return payload, result["warnings"] + warnings


def export_objects(objects):
    return run_private_worker("export", list(objects))


def generate_objects(formulas):
    return run_private_worker("generate", formulas)


def worker(directory, operation):
    import json

    base = Path(directory)
    import faulthandler

    with (base / "worker.log").open("w", encoding="utf-8") as log:
        faulthandler.enable(file=log)
        try:
            run_worker_request(base, operation)
        finally:
            faulthandler.disable()


def run_worker_request(base, operation):
    import json

    try:
        request = json.loads((base / "request.json").read_text(encoding="utf-8"))
        if operation == "export":
            raw, warnings = export_in_worker(
                ((index, (base / f"{index}.bin").read_bytes()) for index in request), base
            )
            result = {"raw": raw, "warnings": warnings}
        elif operation == "generate":
            result = {"warnings": generate_in_worker(base, request)}
        else:
            raise ValueError("Unrecognized private AxMath operation.")
    except Exception as exc:
        result = {"error": str(exc)}
    (base / "result.json").write_text(json.dumps(result, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    worker(sys.argv[1], sys.argv[2])
