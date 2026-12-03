#!/usr/bin/env python3
"""
TTS for Team Fortress 2 - Simple 32-bit Build Entry Point
Minimal entry point that includes tkinter
"""

import sys
import os
import logging
import logging.handlers
from pathlib import Path
import traceback


def wait_for_previous_copy():
    """After an update the new copy is started with --wait-pid <old copy>: wait (at most 20 s) until the old copy
    has closed, so the two never run at the same time or write the settings and log together"""
    if '--wait-pid' not in sys.argv:
        return
    try:
        import ctypes
        pid = int(sys.argv[sys.argv.index('--wait-pid') + 1])
        handle = ctypes.windll.kernel32.OpenProcess(0x00100000, False, pid)  # SYNCHRONIZE
        if handle:
            ctypes.windll.kernel32.WaitForSingleObject(handle, 20000)
            ctypes.windll.kernel32.CloseHandle(handle)
    except (ValueError, IndexError, OSError, AttributeError):
        pass


wait_for_previous_copy()

# Set up logging first
if getattr(sys, 'frozen', False):
    log_dir = Path(sys.executable).parent
else:
    log_dir = Path.cwd()

# Chat is never written to the log (only lengths, voices and names), and the log is capped at about 10 MB:
# tts_tf2.log plus the previous one as tts_tf2.log.1
log_file = log_dir / 'tts_tf2.log'
logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[logging.handlers.RotatingFileHandler(log_file, maxBytes=5_000_000, backupCount=1, encoding='utf-8')]
    # Console output only when there is a console (the windowed exe has none, so sys.stderr is None there)
    + ([logging.StreamHandler()] if sys.stderr else [])
)


def show_fatal_error(error_msg):
    """With no console window, a startup crash would otherwise vanish silently - show it in a pop-up"""
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("TTS TF2 - failed to start", error_msg[-1500:] + f"\n\nFull details are in {log_file}")
        root.destroy()
    except Exception:
        pass

logger = logging.getLogger(__name__)

ONE_COPY_MUTEX = r"Local\TF2Speech-one-copy"     # one per Windows sign-in
MAIN_WINDOW_TITLE = "TTS_GUI - WASAPI Enhanced"    # main_32bit_full's window (it renames it while closing)
_one_copy_mutex = None                             # held until this copy exits


def another_copy_is_running():
    """True if TF2Speech is already running: its window is then brought to the front and this copy must not
    start. Two copies both read the game's chat, so every line is spoken twice, and they write the settings and
    the log over each other. It happens easily: the exe takes a few seconds to show its window, and a second
    double-click in that time starts a second copy (three at once in a bug report of 2026-12-03).

    The copy that runs owns a named mutex. A later copy waits for it: if it is released (the earlier copy was
    just closing - close and reopen in one go) this copy starts normally; if the earlier copy's window shows up,
    that window is brought forward. An earlier copy that has no window after 15 seconds is stuck, and the user
    is asked whether to start anyway. --second-copy skips all of this."""
    global _one_copy_mutex
    if sys.platform != 'win32' or '--second-copy' in sys.argv:
        return False
    try:
        import time
        import ctypes
        from ctypes import wintypes
        kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
        user32 = ctypes.WinDLL('user32', use_last_error=True)
        kernel32.CreateMutexW.restype = wintypes.HANDLE
        kernel32.CreateMutexW.argtypes = [ctypes.c_void_p, wintypes.BOOL, wintypes.LPCWSTR]
        kernel32.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
        kernel32.WaitForSingleObject.restype = wintypes.DWORD
        user32.FindWindowW.restype = wintypes.HWND
        user32.FindWindowW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
        user32.IsWindowVisible.argtypes = user32.IsIconic.argtypes = user32.SetForegroundWindow.argtypes = [wintypes.HWND]
        user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]

        _one_copy_mutex = kernel32.CreateMutexW(None, True, ONE_COPY_MUTEX)
        if not _one_copy_mutex or ctypes.get_last_error() != 183:   # not ERROR_ALREADY_EXISTS: we are the only copy
            return False
        deadline = time.time() + 15
        while time.time() < deadline:
            if kernel32.WaitForSingleObject(_one_copy_mutex, 250) in (0, 0x80):   # released / its owner has exited
                return False                                                     # ours now
            hwnd = user32.FindWindowW('TkTopLevel', MAIN_WINDOW_TITLE)
            if hwnd and user32.IsWindowVisible(hwnd):
                if user32.IsIconic(hwnd):
                    user32.ShowWindow(hwnd, 9)   # SW_RESTORE
                user32.SetForegroundWindow(hwnd)
                logger.info("TF2Speech is already running - showing its window instead of starting a second copy")
                return True
        logger.warning("TF2Speech is already running, but it has no window (stuck?)")
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        start = messagebox.askyesno(
            "TF2Speech is already running",
            "TF2Speech is already running, but its window can't be found - it may be stuck.\n\n"
            "Start another copy anyway?\n\n"
            "(If lines are then spoken twice: end TTS_TF2_64BIT.exe in Task Manager and start TF2Speech again.)")
        root.destroy()
        if start:
            logger.info("Starting a second copy because the user asked for it")
        return not start
    except Exception as e:
        logger.warning(f"Could not check for a copy that is already running: {e}")
        return False


CRASH_FILE = log_dir / 'tts_tf2_crash.log'   # only there while the program runs, or after it died (see below)
_crash_file = None
_recent_errors = {}                           # (where, traceback) -> [time it was last logged, repeats since]


def _log_unexpected(where, exc_type, exc, tb):
    """An error nobody caught, into the log with its traceback. The same one again within a minute is only
    counted, so an error in something that runs four times a second can't fill the log."""
    try:
        import time
        if exc_type is not None and issubclass(exc_type, (SystemExit, KeyboardInterrupt)):
            return
        text = ''.join(traceback.format_exception(exc_type, exc, tb)).rstrip()
        key, now = (where, text), time.time()
        seen = _recent_errors.get(key)
        if seen and now - seen[0] < 60:
            seen[1] += 1
            return
        repeats = f" ({seen[1]} more like it since it was last logged)" if seen and seen[1] else ''
        if len(_recent_errors) > 200:
            _recent_errors.clear()
        _recent_errors[key] = [now, 0]
        logger.error(f"Unexpected error {where}{repeats}:\n{text}")
    except Exception:
        pass


def install_error_reporting():
    """Nothing may fail without a trace. The exe has no console, so an error in a button's code, a timer or a
    background thread used to vanish: the program simply didn't do the thing, and the log said nothing. Each one
    now goes to tts_tf2.log with its traceback.

    A hard crash inside a Windows or audio library can't be logged the normal way - the program is gone. Python's
    faulthandler writes what it can to tts_tf2_crash.log; the next start copies that into the log. The file is
    removed when the program closes properly, so finding it at start-up also tells that the last run did not."""
    global _crash_file
    import threading
    sys.excepthook = lambda t, e, tb: _log_unexpected("in the program", t, e, tb)
    threading.excepthook = lambda a: _log_unexpected(
        f"in the background task '{a.thread.name if a.thread else '?'}'", a.exc_type, a.exc_value, a.exc_traceback)
    try:
        import tkinter
        tkinter.Tk.report_callback_exception = (
            lambda self, t, e, tb: _log_unexpected("in the window (a button, timer or menu)", t, e, tb))
    except Exception as e:
        logger.debug(f"No error reporting for the window: {e}")
    try:
        import faulthandler
        if CRASH_FILE.exists():
            left = CRASH_FILE.read_text(encoding='utf-8', errors='replace').strip()
            CRASH_FILE.unlink()   # fails while another copy (--second-copy) has it open: then it isn't a leftover
            if left:
                logger.error("The previous run of TF2Speech crashed inside a Windows or audio library. "
                             "What Python could catch of it:\n" + left[-6000:])
            else:
                logger.warning("The previous run of TF2Speech did not close normally (ended in Task Manager, a "
                               "crash that left no trace, or the PC was switched off or restarted)")
        _crash_file = open(CRASH_FILE, 'w', encoding='utf-8')
        faulthandler.enable(file=_crash_file, all_threads=True)
    except Exception as e:
        logger.debug(f"No crash file: {e}")


def finish_error_reporting():
    """The program is closing properly: take the crash file away again. Windows libraries sometimes hit a fault
    and recover by themselves; faulthandler writes those down too, so they are passed on to the log."""
    global _crash_file
    try:
        if _crash_file:
            import faulthandler
            faulthandler.disable()
            _crash_file.close()
            _crash_file = None
            survived = CRASH_FILE.read_text(encoding='utf-8', errors='replace').strip()
            CRASH_FILE.unlink()
            if survived:
                logger.warning("A Windows or audio library hit a fault during this run and carried on. "
                               "What Python caught:\n" + survived[-6000:])
    except Exception as e:
        logger.debug(f"Could not tidy the crash file: {e}")
    logger.info("TF2Speech closed normally")


def main():
    """Main entry point"""
    # Simple test mode
    if len(sys.argv) > 1 and sys.argv[1] in ['--test', '-test', '/test']:
        print("Running in test mode...")
        print("\n1. Testing SAPI5...")
        try:
            import pyttsx3
            engine = pyttsx3.init('sapi5')
            print("   [OK] SAPI5 initialized")
            engine.stop()
        except Exception as e:
            print(f"   [FAIL] SAPI5 failed: {e}")
        
        print("\n2. Testing DECtalk...")
        try:
            from dectalk_native import DECtalkNative
            dectalk = DECtalkNative()
            if dectalk.is_available():
                print("   [OK] DECtalk loaded")
        except Exception as e:
            print(f"   [FAIL] DECtalk failed: {e}")
        
        print("\nTest complete!")
        return
    
    # Normal GUI mode
    if another_copy_is_running():
        return
    try:
        logger.info("Starting TTS TF2 GUI...")
        install_error_reporting()

        # Import everything needed for GUI
        import tkinter as tk
        from tkinter import ttk, scrolledtext, messagebox

        # Import the main app
        from main_32bit_full import TTSReplicaWASAPI

        # Create and run app
        app = TTSReplicaWASAPI()
        app.run()
        finish_error_reporting()

    except ImportError as e:
        error_msg = f"Failed to load GUI components: {e}\n\nTraceback:\n{traceback.format_exc()}"
        logger.error(error_msg)
        print(error_msg)
        print("\nThe GUI requires tkinter. You can run in test mode with: --test")
        show_fatal_error(error_msg)
    except Exception as e:
        error_msg = f"Fatal error: {e}\n\nTraceback:\n{traceback.format_exc()}"
        logger.error(error_msg)
        print(error_msg)
        show_fatal_error(error_msg)

if __name__ == "__main__":
    main()