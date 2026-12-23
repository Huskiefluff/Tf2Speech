"""
Turn an audio file of another kind (MP3, WMA...) into a WAV the player can use.

TextAloud 4 writes its lines in whatever file type its own settings say - MP3 on a fresh install - and no longer
lets another program choose. Windows can read those files itself (Media Foundation, part of Windows since 7), so
nothing has to be downloaded; ffmpeg is used when Windows can't (an "N" edition without the media pack, or OGG) and
the DJ or the soundboard has already fetched it.
"""

import os
import wave
import shutil
import logging
import subprocess

logger = logging.getLogger(__name__)

NO_WINDOW = getattr(subprocess, 'CREATE_NO_WINDOW', 0)


class DecodeError(Exception):
    pass


def is_plain_wav(path):
    """True if the player can use the file as it is (whatever its name ends in)"""
    try:
        with wave.open(path, 'rb') as w:
            return w.getnframes() > 0 and w.getsampwidth() in (1, 2, 3, 4)
    except (wave.Error, EOFError, OSError):
        return False


def to_wav(source, wav_path, ffmpeg=None):
    """Write `source` to wav_path as 16-bit PCM. ffmpeg: its path, or None. Raises DecodeError if nothing on this
    PC can read the file."""
    if is_plain_wav(source):
        if os.path.normcase(os.path.abspath(source)) != os.path.normcase(os.path.abspath(wav_path)):
            shutil.copyfile(source, wav_path)
        return
    problems = []
    for name, decode in (('Windows', _with_windows), ('ffmpeg', _with_ffmpeg if ffmpeg else None)):
        if decode is None:
            continue
        try:
            decode(source, wav_path, ffmpeg)
            if is_plain_wav(wav_path):
                return
            problems.append(f"{name}: no sound came out")
        except Exception as e:
            problems.append(f"{name}: {e}")
    raise DecodeError('; '.join(problems))


def _with_ffmpeg(source, wav_path, ffmpeg):
    done = subprocess.run([ffmpeg, '-hide_banner', '-loglevel', 'error', '-nostdin', '-y', '-i', source, '-vn',
                           '-c:a', 'pcm_s16le', '-f', 'wav', wav_path],
                          capture_output=True, timeout=30, creationflags=NO_WINDOW)
    if done.returncode:
        raise DecodeError(done.stderr.decode('utf-8', 'replace').strip()[-200:] or f"exit code {done.returncode}")


# ---------------------------------------------------------------------- Windows' own decoders (Media Foundation)
MF_VERSION = 0x00020070
MFSTARTUP_LITE = 1
FIRST_AUDIO_STREAM = 0xFFFFFFFD
ALL_STREAMS = 0xFFFFFFFE
END_OF_STREAM = 2

MAJOR_TYPE = '48eba18e-f8c9-4687-bf11-0a74c9f96a8f'
SUBTYPE = 'f7e34c9a-42e8-4714-b74b-cb29d72c35e5'
TYPE_AUDIO = '73647561-0000-0010-8000-00aa00389b71'
FORMAT_PCM = '00000001-0000-0010-8000-00aa00389b71'
CHANNELS = '37e48bf5-645e-4c5b-89de-ada9e29b696a'
SAMPLE_RATE = '5faeeae7-0290-4c31-9e8a-c534f68d9dba'
SAMPLE_BITS = 'f2deb57f-40fa-4764-aa33-ed4f2d1ff669'


def _with_windows(source, wav_path, _ffmpeg=None):
    import uuid
    import ctypes
    from ctypes import wintypes

    HRESULT = ctypes.c_long
    PTR = ctypes.c_void_p

    def guid(text):
        return (ctypes.c_ubyte * 16).from_buffer_copy(uuid.UUID(text).bytes_le)

    def ok(result, what):
        if result < 0:
            raise DecodeError(f"{what} failed (0x{result & 0xFFFFFFFF:08X})")

    def call(obj, index, argtypes, *args):
        """Method number `index` of a COM object"""
        table = ctypes.cast(ctypes.cast(obj, ctypes.POINTER(PTR))[0], ctypes.POINTER(PTR))
        return ctypes.WINFUNCTYPE(HRESULT, PTR, *argtypes)(table[index])(obj, *args)

    def release(obj):
        if obj:
            call(obj, 2, ())

    def number(media_type, key):
        value = wintypes.UINT()
        ok(call(media_type, 7, (PTR, PTR), guid(key), ctypes.byref(value)), "reading the format")  # GetUINT32
        return value.value

    ole32 = ctypes.WinDLL('ole32')
    mfplat = ctypes.WinDLL('mfplat')
    mfread = ctypes.WinDLL('mfreadwrite')
    mfplat.MFStartup.argtypes = [wintypes.ULONG, wintypes.DWORD]
    mfplat.MFCreateMediaType.argtypes = [PTR]
    mfread.MFCreateSourceReaderFromURL.argtypes = [wintypes.LPCWSTR, PTR, PTR]
    for function in (mfplat.MFStartup, mfplat.MFCreateMediaType, mfread.MFCreateSourceReaderFromURL):
        function.restype = HRESULT

    ole32.CoInitializeEx.argtypes = [PTR, wintypes.DWORD]
    ole32.CoInitializeEx.restype = HRESULT
    com = ole32.CoInitializeEx(None, 0)  # fails harmlessly when this thread already uses COM the other way
    started = False
    reader, wanted, actual = PTR(), PTR(), PTR()
    try:
        ok(mfplat.MFStartup(MF_VERSION, MFSTARTUP_LITE), "starting Media Foundation")
        started = True
        ok(mfread.MFCreateSourceReaderFromURL(os.path.abspath(source), None, ctypes.byref(reader)), "opening the file")
        ok(mfplat.MFCreateMediaType(ctypes.byref(wanted)), "MFCreateMediaType")
        ok(call(wanted, 24, (PTR, PTR), guid(MAJOR_TYPE), guid(TYPE_AUDIO)), "SetGUID")
        ok(call(wanted, 24, (PTR, PTR), guid(SUBTYPE), guid(FORMAT_PCM)), "SetGUID")
        call(reader, 4, (wintypes.DWORD, wintypes.BOOL), ALL_STREAMS, False)  # not a cover picture, for example
        ok(call(reader, 4, (wintypes.DWORD, wintypes.BOOL), FIRST_AUDIO_STREAM, True), "finding the sound")
        ok(call(reader, 7, (wintypes.DWORD, PTR, PTR), FIRST_AUDIO_STREAM, None, wanted), "decoding to PCM")
        ok(call(reader, 6, (wintypes.DWORD, PTR), FIRST_AUDIO_STREAM, ctypes.byref(actual)), "reading the format")
        with wave.open(wav_path, 'wb') as out:
            out.setnchannels(number(actual, CHANNELS))
            out.setsampwidth(number(actual, SAMPLE_BITS) // 8)
            out.setframerate(number(actual, SAMPLE_RATE))
            flags = wintypes.DWORD()
            while not flags.value & END_OF_STREAM:
                sample, buffer = PTR(), PTR()
                try:
                    ok(call(reader, 9, (wintypes.DWORD, wintypes.DWORD, PTR, PTR, PTR, PTR), FIRST_AUDIO_STREAM, 0,
                            None, ctypes.byref(flags), None, ctypes.byref(sample)), "reading the sound")
                    if not sample:
                        continue  # a gap, or the end
                    ok(call(sample, 41, (PTR,), ctypes.byref(buffer)), "ConvertToContiguousBuffer")
                    data, length = PTR(), wintypes.DWORD()
                    ok(call(buffer, 3, (PTR, PTR, PTR), ctypes.byref(data), None, ctypes.byref(length)), "Lock")
                    try:
                        out.writeframesraw(ctypes.string_at(data, length.value))
                    finally:
                        call(buffer, 4, ())
                finally:
                    release(buffer)
                    release(sample)
    finally:
        for obj in (actual, wanted, reader):
            release(obj)
        if started:
            mfplat.MFShutdown()
        if com >= 0:
            ole32.CoUninitialize()
