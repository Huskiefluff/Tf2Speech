"""
SAM - Software Automatic Mouth (Don't Ask Software, 1982): the talking voice of the Commodore 64, the Atari 8-bit
computers and the Apple II. A small helper, sam.exe, built from the reverse-engineered C version (tools/sam,
unmodified), writes each line to a WAV file, which plays like DECtalk: same output device, volume slider, !stop,
mutes and music ducking.

SAM's text buffer is 256 bytes - the text AND the phonemes it turns into - so a line is said a short piece at a
time and the pieces are joined.
"""

import os
import re
import sys
import wave
import array
import logging
import subprocess
import unicodedata
from pathlib import Path

logger = logging.getLogger(__name__)

PREFIX = "[SAM] "
NO_WINDOW = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
# The presets from SAM's manual: speed, pitch, throat, mouth
PRESETS = {
    "SAM": (72, 64, 128, 128),
    "Elf": (72, 64, 110, 160),
    "Little Robot": (92, 60, 190, 190),
    "Stuffy Guy": (82, 72, 110, 105),
    "Little Old Lady": (82, 32, 145, 145),
    "Extra-Terrestrial": (100, 64, 150, 200),
}
PIECE = 80     # characters per sam.exe run - its 256-byte buffer also has to hold the phonemes
LONGEST_WORD = 24   # SAM can't say one 80-letter "word" (its phonemes don't fit), so long ones are cut up
GAIN = 0.45    # SAM's 8-bit sound is full-scale; this brings it close to the other voices' loudness
RATE = 22050
WORDS = {'&': ' AND ', '%': ' PERCENT ', '@': ' AT ', '+': ' PLUS ', '=': ' EQUALS ', '#': ' NUMBER '}


def helper_path():
    """sam.exe: unpacked next to the program in the built exe, in src\\ when run from source"""
    base = Path(getattr(sys, '_MEIPASS', Path(__file__).parent))
    return base / 'sam.exe'


def clean(text):
    """What SAM can read: capitals, digits, spaces and . , ? ! ' - other signs become words or spaces. Nothing is
    left that starts with '-', so chat text can never be taken as one of sam.exe's options."""
    text = unicodedata.normalize('NFKD', text or '')
    text = ''.join(c for c in text if not unicodedata.combining(c))   # café -> cafe
    text = text.replace('’', "'")
    for sign, word in WORDS.items():
        text = text.replace(sign, word)
    text = re.sub(r"[^A-Z0-9 .,?!']+", ' ', text.upper())
    return ' '.join(text.split())


def pieces(text, size=PIECE):
    """Split cleaned text at sentence ends, then between words, into pieces of at most size characters"""
    out = []
    for sentence in re.split(r'(?<=[.?!])\s+', text):
        current = ''
        words = [w[i:i + LONGEST_WORD] for w in sentence.split() for i in range(0, len(w), LONGEST_WORD)]
        for word in words:
            if current and len(current) + 1 + len(word) > size:
                out.append(current)
                current = word
            else:
                current = f'{current} {word}' if current else word
        if current:
            out.append(current)
    return out


class SamVoices:
    def available(self):
        return helper_path().exists()

    def voice_names(self):
        return [PREFIX + name for name in PRESETS] if self.available() else []

    def render(self, text, name, wav_path, should_stop=None):
        """Write text in SAM preset name to wav_path (16-bit, 22050 Hz). True when done; False if there was nothing
        SAM could say or it was stopped."""
        if name not in PRESETS:
            raise ValueError(f"unknown SAM voice: {name}")
        speed, pitch, throat, mouth = PRESETS[name]
        parts = pieces(clean(text))
        if not parts:
            return False
        samples = array.array('h')
        piece_wav = str(wav_path) + '.piece.wav'
        try:
            for part in parts:
                if should_stop and should_stop():
                    return False
                if os.path.exists(piece_wav):
                    os.remove(piece_wav)
                args = [str(helper_path()), '-speed', str(speed), '-pitch', str(pitch), '-throat', str(throat),
                        '-mouth', str(mouth), '-wav', piece_wav] + part.split()
                try:
                    subprocess.run(args, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                                   stderr=subprocess.DEVNULL, creationflags=NO_WINDOW, timeout=10)
                except subprocess.TimeoutExpired:
                    logger.warning(f"SAM took too long on a piece of {len(part)} characters - skipped")
                    continue
                if not os.path.exists(piece_wav):
                    logger.warning(f"SAM couldn't say a piece of {len(part)} characters - skipped")
                    continue
                with wave.open(piece_wav) as w:
                    data = w.readframes(w.getnframes())
                samples.extend(int((b - 128) * 256 * GAIN) for b in data)   # 8-bit unsigned -> 16-bit
        finally:
            try:
                if os.path.exists(piece_wav):
                    os.remove(piece_wav)
            except OSError:
                pass
        if not samples:
            return False
        with wave.open(str(wav_path), 'wb') as w:
            w.setnchannels(1)
            w.setsampwidth(2)
            w.setframerate(RATE)
            w.writeframes(samples.tobytes())
        return True
