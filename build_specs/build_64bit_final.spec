# -*- mode: python ; coding: utf-8 -*-
# 64-bit Build - SINGLE EXE FILE - Final Version without Acapela
# Self-contained executable that extracts to exe directory

import os
import sys
from pathlib import Path
from PyInstaller.utils.hooks import collect_submodules

block_cipher = None

# Base path - this spec lives in build_specs\, so the project is one folder up (works wherever it's cloned)
project_root = Path(SPECPATH).parent

# git doesn't keep empty folders, so make sure the bundled temp folder exists on a fresh clone
(project_root / 'voice_data' / 'temp').mkdir(parents=True, exist_ok=True)

# The Python running PyInstaller (its Tcl/Tk files get bundled) - C:\Python313 on the original build PC
python64_path = Path(sys.base_prefix)

# Collect all tkinter submodules
tkinter_modules = collect_submodules('tkinter')

# Build data list - Include only DECtalk voices (Acapela removed)
datas = [
    # DECtalk vs6 files - ALL languages (us, uk, fr, gr, sp, la)
    (str(project_root / 'voice_data' / 'dectalk' / 'vs6'), 'dectalk/vs6'),
    
    # DECtalk extended voices from GitHub
    (str(project_root / 'voice_data' / 'dectalk' / 'extended'), 'dectalk/extended'),
    
    # 32-bit helper that speaks with old SAPI 4 voices (built from tools/sapi4_tts)
    (str(project_root / 'src' / 'sapi4_tts.exe'), '.'),
    # 32-bit helper for Windows voices that only exist as 32-bit (built from tools/sapi32_tts)
    (str(project_root / 'src' / 'sapi32_tts.exe'), '.'),

    # SAM (Software Automatic Mouth, 1982), built from tools/sam
    (str(project_root / 'src' / 'sam.exe'), '.'),

    # CHIMERA (Jameson Hodge's vocal synth, MIT): chimera.exe built from tools/chimera, and its beatbox drum sounds
    (str(project_root / 'src' / 'chimera.exe'), '.'),
    (str(project_root / 'src' / 'chimera_beat'), 'chimera_beat'),

    # Create empty temp directory
    (str(project_root / 'voice_data' / 'temp'), 'temp'),
    
    # TCL/TK runtime files for tkinter GUI  
    # PyInstaller expects these in specific directories
    (str(python64_path / 'tcl' / 'tcl8.6'), '_tcl_data/tcl/tcl8.6'),
    (str(python64_path / 'tcl' / 'tk8.6'), '_tk_data/tk/tk8.6'),
]

# Main analysis
a = Analysis(
    [str(project_root / 'src' / 'main_32bit_simple.py')],  # Still using same entry point
    pathex=[str(project_root / 'src')],
    binaries=[
        # Tkinter DLLs for GUI - 64-bit versions
        (str(python64_path / 'DLLs' / '_tkinter.pyd'), '.'),
        (str(python64_path / 'DLLs' / 'tcl86t.dll'), '.'),
        (str(python64_path / 'DLLs' / 'tk86t.dll'), '.'),
    ],
    datas=datas,
    hiddenimports=[
        # Core TTS
        'pyttsx3',
        'pyttsx3.drivers',
        'pyttsx3.drivers.sapi5',
        
        # Windows COM
        'win32com',
        'win32com.client',
        'pythoncom',
        'comtypes',
        'comtypes.client',
        
        # Audio processing
        'numpy',
        'pyaudio',
        'wave',
        
        # System
        'ctypes',
        'winreg',
        'subprocess',
        'socket',
        
        # GUI - Force include tkinter and all submodules
        'tkinter',
        'tkinter.ttk',
        'tkinter.scrolledtext',
        'tkinter.messagebox',
        'tkinter.filedialog',
        '_tkinter',
    ] + tkinter_modules + [
        
        # Utilities
        'tempfile',
        'threading',
        'queue',
        'logging',
        'json',
        'pathlib',
        'typing',
        'time',
        'struct',
        'io',
        'os',
        'sys',
        're',
        
        # Our modules
        'temp_utils',
        'main_32bit_full',
        'dectalk_native',
        'sapi5_direct',
        'drg_monitor',  # New DRG monitor for Deep Rock Galactic support
        'dj_player',  # DJ window (music + YouTube via ffmpeg/yt-dlp)
        'soundboard',  # chat soundboard (Sven ChatSounds style)
        'textaloud_voice',  # TextAloud voices (Will From Afar) via TextAloud's automation interface
        'game_console',  # console commands run in the game after a map change
        'ui_theme',  # flat Light/Dark and Classic looks, scaling, scrolling tabs, smooth resizing
        'voice_installer',  # Voices tab: Windows' extra voices, free Piper voices
        'sapi4_voice',  # old SAPI 4 voices (Sam 4.0, TruVoice/BonziBuddy) via sapi4_tts.exe
        'sapi32_voice',  # Windows voices that only exist as 32-bit (Loquendo...) via sapi32_tts.exe
        'audio_decode',  # TextAloud lines saved as MP3/WMA
        'sam_voice',  # SAM (C64 / Atari / Apple II voice) via sam.exe
        'chimera_engine',  # CHIMERA: runs chimera.exe, sings and mixes songs, instruments, effects
        'chimera_voice',  # [Chimera] TTS voices (presets + your own)
        'chimera_tunes',  # public-domain tunes, fitting words onto a tune, chords
        'chimera_convert',  # MusicXML and MIDI / karaoke -> songs
        'chimera_studio',  # the Chimera window and !sing
        'xml.etree.ElementTree',
        'zipfile',
        'zlib',
        'text_normalize',  # emoji and text smileys said by name, Piper spells abbreviations
        'updater',  # new versions from the GitHub releases
        'version',  # APP_VERSION
        'urllib.request',
        'array',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'matplotlib',
        'PIL',
        'pandas',
        'notebook',
        'jupyter',
        'IPython',
        'tornado',
        'jedi',
        'cv2',
        'opencv',
        'pytest',
        'setuptools',
        'pip',
        'wheel',
        'cryptography',
        'h5py',
        'numba',
        'sqlalchemy',
        'flask',
        'django',
        'requests',
        'urllib3',
        'certifi',
        # not used by TF2Speech (and sounddevice's PortAudio comes with ASIO, which has its own licence)
        'scipy',
        'sounddevice',
        '_sounddevice_data',
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

# Windows' own runtime pieces (api-ms-win-*.dll, ucrtbase.dll) come with Windows 10/11. Leave them out even when
# another program on PATH carries copies (e.g. UVtools), so the exe doesn't change with what's installed here.
a.binaries = [b for b in a.binaries if not (b[0].lower().startswith('api-ms-win-') or b[0].lower() == 'ucrtbase.dll')]

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='TTS_TF2_64BIT',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=['*.dll', 'tcl86t.dll', 'tk86t.dll'],  # Don't compress DLLs or Tk files
    runtime_tmpdir=None,  # Use default extraction (will use _MEIPASS)
    console=False,  # no cmd window; everything is still logged to tts_tf2.log next to the exe
    disable_windowed_traceback=False,
    argv_emulation=False,
    # Note: No target_arch specified - defaults to 64-bit on 64-bit Python
    codesign_identity=None,
    entitlements_file=None,
    icon=None,
    version_file=None,
)