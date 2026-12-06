"""
[Chimera] voices for the TTS: CHIMERA's simulated human voice speaking chat lines (see chimera_engine).

Every voice is a body (male, female or child, optionally bigger or smaller), a speaking pitch and speed, a voice
colour (breathy, rough, vocal fry, pressed, whisper, flat robot pitch) and an optional effect (robot, radio,
megaphone, hall...). The presets are below; players' own voices are made in the Voices tab and saved in
config['chimera_voices'] as {name: {"base", "size", "pitch", "speed", "breathy", "rough", "fry", "tension",
"flat", "whisper", "effect"}}.

A line is said a sentence at a time, the sentences rendered side by side, so long lines don't wait longer. The WAV
plays like DECtalk: same output device, volume slider, !stop, mutes and music ducking.
"""

import os
import re
import shutil
import logging
import concurrent.futures as cf

import numpy as np

import chimera_engine as engine

logger = logging.getLogger(__name__)

PREFIX = "[Chimera] "
SPEAKING_F0 = {'male': 112.0, 'female': 205.0, 'child': 250.0}
# name: {body, f0, rate, accent (0 = flat pitch), source {breathiness, roughness, fry, tension, pressure, voiced,
# drift, brightness}, fx (an engine.FX_PRESETS name)}
PRESETS = {
    "Male": dict(body='male'),
    # The female body as the engine ships it sounds "loose, airy" and its "thanks" comes out as "hanks": its folds
    # stay apart for long in every cycle (open 0.13) on top of the default breathiness. Here they close more
    # (open 0.05), with less breath, a slightly firmer voice and a touch of brightness - picked by ear from five
    # (brightness alone, at 0.8, added a "bad speaker" edge: it makes the folds snap shut).
    "Female": dict(body='female:open=0.05', source={'tension': 0.6, 'breathiness': 0.05, 'brightness': 0.4}),
    "Kid": dict(body='child'),
    "Slow and Clear": dict(body='male', f0=104.0, rate=0.82),
    "Foreman": dict(body='male:scale=1.22,pharynx=1.14,fold=1.4,open=-0.06', f0=92.0, rate=0.9,
                    source={'tension': 0.42}),
    "Big Man": dict(body='male:scale=1.15,pharynx=1.08,fold=1.25,open=-0.03', f0=80.0, rate=0.88,
                    source={'tension': 0.6}),
    "Giant": dict(body='male:scale=1.3,pharynx=1.18,fold=1.5', f0=66.0, rate=0.8),
    "Tiny": dict(body='child:scale=0.85', f0=330.0, rate=1.12),
    "Old Timer": dict(body='male', f0=100.0, rate=0.85, source={'roughness': 0.45, 'fry': 0.3, 'breathiness': 0.3}),
    "Gravel": dict(body='male', f0=86.0, rate=0.92, source={'roughness': 0.6, 'fry': 0.45}),
    "Whisper": dict(body='female', rate=0.88, source={'voiced': False}),
    "Robot": dict(body='male', f0=100.0, rate=0.92, accent=0.0, source={'drift': 0.0, 'roughness': 0.0},
                  fx='Robot'),
    "Monotone": dict(body='male', rate=0.95, accent=0.0, source={'drift': 0.0}),
    "Announcer": dict(body='male', f0=98.0, rate=0.88, source={'tension': 0.6}, fx='Hall'),
    "Radio Operator": dict(body='male', rate=1.05, fx='Radio'),
    "Megaphone": dict(body='male', f0=118.0, fx='Megaphone'),
    "Ghost": dict(body='female', f0=180.0, rate=0.8, source={'breathiness': 0.55}, fx='Ghost'),
    "Alien": dict(body='child:scale=0.9', f0=260.0, fx='Alien'),
    "8-bit": dict(body='male', fx='8-bit'),
}
CUSTOM_DEFAULT = {"base": "male", "size": 1.0, "pitch": 0, "speed": 1.0, "breathy": 0.15, "rough": 0.1,
                  "fry": 0.0, "tension": 0.5, "flat": False, "whisper": False, "effect": "None"}
PIECE = 180          # characters per render: a line is cut at sentence ends (then commas, then words)
SAMPLE_LINE = "Hello! This is {name}, a voice from the Chimera vocal synth. Nice shot, gg."


def custom_spec(v):
    """A Voices-tab voice -> an engine spec"""
    v = dict(CUSTOM_DEFAULT, **(v or {}))
    base = v['base'] if v['base'] in SPEAKING_F0 else 'male'
    size = min(1.4, max(0.75, float(v['size'])))
    body = base if abs(size - 1.0) < 0.005 else f"{base}:scale={size:.2f}"
    f0 = SPEAKING_F0[base] * 2 ** (float(v['pitch']) / 12) / size ** 0.5
    source = {'breathiness': float(v['breathy']), 'roughness': float(v['rough']), 'fry': float(v['fry']),
              'tension': float(v['tension'])}
    if v.get('whisper'):
        source['voiced'] = False
    spec = dict(body=body, f0=round(f0, 1), rate=min(1.6, max(0.6, float(v['speed']))), source=source)
    if v.get('flat'):
        spec['accent'] = 0.0
        source['drift'] = 0.0
    if v.get('effect') and v['effect'] != 'None':
        spec['fx'] = v['effect']
    return spec


def pieces(text, size=PIECE):
    """Cut a line at sentence ends, then commas, then between words, into pieces of at most size characters"""
    out = []
    for sentence in re.split(r'(?<=[.!?])\s+', text):
        if len(sentence) <= size:
            if sentence.strip():
                out.append(sentence.strip())
            continue
        current = ''
        for chunk in re.split(r'(?<=[,;:])\s+', sentence):
            words = chunk.split()
            for w in words:
                if current and len(current) + 1 + len(w) > size:
                    out.append(current)
                    current = w
                else:
                    current = f"{current} {w}" if current else w
        if current:
            out.append(current)
    return out


# How a sentence is said depends on how it ends. The engine by itself lifts a question's last vowel by a small
# fixed step and says "!" exactly like a full stop; both were noticed by ear ("guess what?" is "not very questiony",
# and the "HA!" after it "very un-enthused").
QUESTION_RISE = 1.8              # a question's last vowel climbs to this multiple of the voice's pitch (~10 semitones)
# an exclamation, by its number of "!" (1, 2, 3 or more): the whole sentence sits higher, its stressed syllables
# jump further (the last one then falls furthest), and the voice presses harder
EXCLAIM = {1: dict(f0=1.10, accent=0.32, tension=0.08), 2: dict(f0=1.15, accent=0.38, tension=0.12),
           3: dict(f0=1.20, accent=0.44, tension=0.15)}


def expressive(spec, piece):
    """The settings for one sentence: the voice's own, moved by the sentence's ending - "?" rises, "!" is
    excited (so is a sentence typed all in capitals), "?!" is both. Flat voices (Robot, Monotone, a custom voice
    set to flat) stay flat."""
    if spec.get('accent') == 0.0:
        return spec
    ending = re.search(r'([.!?]*)\s*$', piece).group(1)
    letters = re.sub(r'_h\d+[vc]\d+', '', piece)                  # hold marks are not letters
    letters = re.sub(r'[^A-Za-z]', '', letters)
    shout = ending.count('!') or (1 if len(letters) >= 4 and letters.isupper() else 0)
    if not shout and '?' not in ending:
        return spec
    out = dict(spec)
    if '?' in ending:
        out['rise'] = QUESTION_RISE
    if shout:
        e = EXCLAIM[min(3, shout)]
        base = spec.get('f0') or SPEAKING_F0.get(str(spec.get('body', 'male')).split(':')[0], 112.0)
        out['f0'] = round(base * e['f0'], 1)
        out['accent'] = e['accent']
        source = dict(spec.get('source') or {})
        if source.get('voiced', True):
            source['tension'] = round(min(0.9, source.get('tension', 0.5) + e['tension']), 3)
        out['source'] = source
    return out


def trim(x, keep=0.06):
    """Cut silence after the last sound, leaving `keep` seconds"""
    loud = np.nonzero(np.abs(x) > 0.004)[0]
    if not len(loud):
        return x[:0]
    return x[:min(len(x), loud[-1] + int(keep * engine.FS))]


class ChimeraVoices:
    def __init__(self, custom=None):
        self.custom = custom if custom is not None else {}

    def available(self):
        return engine.available()

    def names(self):
        return list(PRESETS) + sorted(n for n in self.custom if n not in PRESETS)

    def voice_names(self):
        return [PREFIX + n for n in self.names()] if self.available() else []

    def spec(self, name):
        if name in self.custom and name not in PRESETS:
            return custom_spec(self.custom[name])
        if name in PRESETS:
            return dict(PRESETS[name])
        raise ValueError(f"unknown Chimera voice: {name}")

    def render(self, text, name, wav_path, should_stop=None, spec=None):
        """Say text in voice `name` (or a given spec) into wav_path (16-bit, 48 kHz). True when done; False if there
        was nothing to say or it was stopped."""
        spec = spec or self.spec(name)
        parts = pieces(engine.speech_text(text, holds=True))   # stretched words keep their hold marks for say()
        if not parts:
            return False
        stopped = should_stop or (lambda: False)
        folder = engine.work_dir()
        try:
            with cf.ThreadPoolExecutor(min(len(parts), 4)) as pool:
                futures = [pool.submit(engine.say, p, expressive(spec, p), folder) for p in parts]
                audio = []
                for f in futures:
                    if stopped():
                        for g in futures:
                            g.cancel()
                        return False
                    audio.append(f.result())
        finally:
            shutil.rmtree(folder, ignore_errors=True)
        gap = np.zeros(int(0.12 * engine.FS), np.float32)
        joined = []
        for k, a in enumerate(audio):
            a = trim(a)
            if len(a):
                joined += [a, gap] if k < len(audio) - 1 else [a]
        if not joined:
            return False
        x = np.concatenate(joined)
        if spec.get('fx'):
            x = engine.apply_fx(x, engine.FX_PRESETS.get(spec['fx'], {}))
        x = engine.fit_level(trim(x, keep=0.15))
        engine.write_wav(wav_path, x)
        return True
