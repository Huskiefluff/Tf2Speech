"""
Windows voices that only exist as 32-bit (Loquendo's, for example). TF2Speech is a 64-bit program, and Windows
doesn't show it those. A small 32-bit helper (sapi32_tts.exe, built from tools/sapi32_tts) speaks them through
Windows' own speech interface and writes each line to a WAV file, which plays like DECtalk: same output device,
!stop, mutes and music ducking. No voices are included - they have to be installed on the PC.
"""

import re
import sys
import logging

from sapi4_voice import Sapi4Voices, helper_path

logger = logging.getLogger(__name__)

PREFIX = "[32-bit] "
HELPER = 'sapi32_tts.exe'
# Some voices read their own commands from the text (Loquendo's start with a backslash and can play files), so
# chat text goes in without the characters those are made of - as with TextAloud
TAG_CHARS = re.compile(r'[{}<>\\]')


class Sapi32Voices(Sapi4Voices):
    """The same helper protocol as the SAPI 4 voices. own_names() gives the names of the Windows voices the
    program can use by itself: those are left out."""
    KIND = "32-bit"
    PREFIX = PREFIX
    HELPER = HELPER

    def __init__(self, own_names, idle_minutes=10):
        super().__init__(idle_minutes)
        self.own_names = own_names

    def available(self):
        return sys.maxsize > 2 ** 32 and helper_path(HELPER).exists()  # a 32-bit program sees them itself

    def refresh(self):
        """Ask the helper which voices are installed and keep the ones only it can use"""
        voices = {}
        own = {name.casefold() for name in self.own_names()}
        if own and self.available():  # without the program's own list every Windows voice would show up twice
            with self.lock:
                try:
                    lines = self._ask("LIST", 15, until=lambda l: l == "END") or []
                except OSError as e:
                    logger.warning(f"32-bit voice helper didn't start: {e}")
                    lines = []
                for line in lines:
                    if line.startswith("VOICE\t"):
                        name = line.split("\t")[1]
                        if name and name.casefold() not in own:
                            voices.setdefault(name, (name, None, None))
                if not voices:
                    self._kill()  # nothing for it to do
        self.voices = voices
        return voices

    def render(self, text, name, wav_path, should_stop=None):
        return super().render(TAG_CHARS.sub(' ', text or ''), name, wav_path, should_stop)
