"""
Temporary file utilities for TTS system
Ensures temp files are created within the application bundle, not Windows temp
"""

import os
import sys
import tempfile
from pathlib import Path
import logging
import atexit
import shutil

logger = logging.getLogger(__name__)

# Track temp files for cleanup
_temp_files = set()
_temp_dir = None

def get_temp_dir():
    """
    Get the temporary directory for the application.
    For frozen builds, uses _MEIPASS or exe directory.
    For development, uses project temp directory.
    """
    global _temp_dir
    
    if _temp_dir is not None:
        return _temp_dir
    
    if getattr(sys, 'frozen', False):
        # Running in PyInstaller bundle
        if hasattr(sys, '_MEIPASS'):
            # Use the extracted bundle directory for temp files
            temp_dir = Path(sys._MEIPASS) / "temp"
        else:
            # Fallback to exe directory if _MEIPASS not available
            exe_dir = Path(sys.executable).parent
            temp_dir = exe_dir / "temp"
    else:
        # Development mode - use project temp directory
        temp_dir = Path(__file__).parent.parent / "voice_data" / "temp"
    
    # Ensure temp directory exists
    temp_dir.mkdir(parents=True, exist_ok=True)
    logger.debug(f"Using temp directory: {temp_dir}")
    
    _temp_dir = temp_dir
    return temp_dir

def get_temp_file(suffix='', prefix='tts_'):
    """
    Create a temporary file in the application's temp directory.
    Returns the full path to the temp file.
    """
    temp_dir = get_temp_dir()
    # The folder sits in Windows' Temp folder, which Windows' own clean-up (Storage Sense / Disk Cleanup) may
    # empty while the TTS is running - make it again instead of failing every line until a restart
    temp_dir.mkdir(parents=True, exist_ok=True)

    # Create temp file in our directory
    fd, path = tempfile.mkstemp(suffix=suffix, prefix=prefix, dir=str(temp_dir))
    os.close(fd)  # Close the file descriptor
    
    # Track for cleanup
    _temp_files.add(path)
    
    logger.debug(f"Created temp file: {path}")
    return path

def release_temp_file(path):
    """Delete a temp file as soon as it's finished with. Retries briefly (a just-killed say.exe or a closing
    player can hold it for a moment); if it still can't go, it stays tracked for the exit cleanup."""
    import time
    for attempt in range(5):
        try:
            if os.path.exists(path):
                os.unlink(path)
            _temp_files.discard(path)
            return True
        except OSError:
            time.sleep(0.1)
    logger.warning(f"Could not delete temp file yet (will retry at exit): {path}")
    return False

def _process_alive(pid):
    """True if a process with this id exists (Windows)"""
    try:
        import ctypes
        k = ctypes.windll.kernel32
        k.OpenProcess.restype = ctypes.c_void_p
        handle = k.OpenProcess(0x1000, False, int(pid))            # PROCESS_QUERY_LIMITED_INFORMATION
        if not handle:
            return ctypes.GetLastError() == 5                      # access denied: it exists, it just isn't ours
        code = ctypes.c_ulong(0)
        ok = k.GetExitCodeProcess(ctypes.c_void_p(handle), ctypes.byref(code))
        k.CloseHandle(ctypes.c_void_p(handle))
        return bool(ok) and code.value == 259                      # STILL_ACTIVE
    except Exception:
        return True                                                # can't tell: assume it is, and leave the folder


def bundle_dir_in_use(folder):
    """True while a running copy of the program still lives in this unpack folder.

    Renaming the folder is NOT a test: Windows lets a folder be renamed while DLLs inside it are loaded. That is
    how starting a second copy once emptied the folder of a copy that was running (2026-12-01: its chimera.exe,
    DECtalk and SAM helpers vanished mid-session). Two checks that do hold: the folder's name carries the process
    id of the copy that made it (_MEI<pid><digit>), and a loaded DLL cannot be opened for writing."""
    folder = Path(folder)
    digits = folder.name[4:]
    if digits.isdigit() and len(digits) > 1 and _process_alive(int(digits[:-1])):
        return True
    probes = (list(folder.glob('python3*.dll')) + list(folder.glob('VCRUNTIME*.dll')) + list(folder.glob('*.pyd'))[:4]
              + list(folder.glob('*.dll'))[:4])
    for probe in probes:
        try:
            with open(probe, 'r+b'):
                pass
        except PermissionError:
            return True
        except OSError:
            continue
    return False


def cleanup_orphaned_bundle_dirs():
    """
    The packaged exe unpacks itself into its _MEIxxxxxx folder (in %TEMP%) each run and deletes it on a clean exit,
    but a crash, a force-close or shutting the PC down with the TTS open leaves the folder behind. Remove the ones
    left by earlier runs of THIS app (they contain dectalk/vs6, or are an "_old" folder an earlier clean-up
    left). A folder another running copy still lives in is left alone - see bundle_dir_in_use().
    """
    if not (getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS')):
        return 0
    return cleanup_bundle_dirs_in(Path(sys._MEIPASS).resolve().parent, Path(sys._MEIPASS).resolve())


def cleanup_bundle_dirs_in(parent, current=None):
    removed = 0
    for folder in Path(parent).glob('_MEI*'):
        try:
            if not folder.is_dir() or (current is not None and folder.resolve() == current):
                continue
            ours = (folder / 'dectalk' / 'vs6').is_dir() or folder.name.endswith('_old')
            if not ours:
                continue  # another program's folder
            if bundle_dir_in_use(folder):
                continue
            doomed = folder if folder.name.endswith('_old') else folder.with_name(folder.name + '_old')
            if doomed != folder:
                os.rename(folder, doomed)
        except OSError:
            continue
        shutil.rmtree(doomed, ignore_errors=True)
        removed += 1
    if removed:
        logger.info(f"Removed {removed} leftover temp folder(s) from earlier runs")
    return removed

def cleanup_old_temp_files(max_age_hours=24):
    """
    Clean up old temporary files from the temp directory.
    """
    import time

    temp_dir = get_temp_dir()
    current_time = time.time()
    max_age_seconds = max_age_hours * 3600

    try:
        for file_path in list(temp_dir.glob("tts_*")) + list(temp_dir.glob("dectalk_*")):
            if file_path.is_file():
                file_age = current_time - file_path.stat().st_mtime
                if file_age > max_age_seconds:
                    try:
                        file_path.unlink()
                        logger.debug(f"Deleted old temp file: {file_path}")
                    except Exception as e:
                        logger.warning(f"Could not delete temp file {file_path}: {e}")
    except Exception as e:
        logger.warning(f"Error cleaning temp files: {e}")

def cleanup_on_exit():
    """
    Clean up all temp files created during this session.
    Called automatically on exit.
    """
    for path in _temp_files:
        try:
            if os.path.exists(path):
                os.unlink(path)
                logger.debug(f"Cleaned up temp file: {path}")
        except Exception as e:
            logger.warning(f"Could not clean up temp file {path}: {e}")
    
    # Clear the set
    _temp_files.clear()
    
    # If running from _MEIPASS, don't delete the temp dir itself
    # as PyInstaller manages it
    if not (getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS')):
        # In development or portable mode, clean empty temp dir
        temp_dir = get_temp_dir()
        if temp_dir and temp_dir.exists():
            try:
                # Only remove if empty
                if not any(temp_dir.iterdir()):
                    temp_dir.rmdir()
                    logger.debug(f"Removed empty temp directory: {temp_dir}")
            except Exception as e:
                logger.debug(f"Could not remove temp directory: {e}")

# Register cleanup function to run on exit
atexit.register(cleanup_on_exit)