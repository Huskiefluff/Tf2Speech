"""
CHIMERA engine for TF2Speech.

CHIMERA (Jameson Hodge, github.com/jamesondh/chimera-vocal-synth, MIT licence) is a physical model of a human voice -
lungs, vocal folds and a moving vocal tract - so the same engine speaks, sings, beatboxes and plays its animal voices
(seal, songbird, alligator) as synth instruments. The sound is made by chimera.exe: a build of CHIMERA's command
line with its dictionaries built in, plus local additions (tools/chimera): `render say` (speech with a chosen
pitch, speed and voice colour), `render creature-notes` (a creature played as a synth), custom bodies
(`male:scale=1.2,pharynx=1.1,...`), and for sung notes a voice colour ("source") and the singer's formant ("ring").

This module runs chimera.exe at below-normal priority (so a game never stutters), cleans chat text for it, and
sings and mixes whole songs: every part is cut into phrases at its rests and the phrases are rendered side by side,
then mixed in stereo with reverb, a drum machine made of CHIMERA's own beatbox sounds and an optional piano.
numpy only.

Song file (JSON) - the same format as the album's choir files:
  {"title", "bpm", "vibrato"?, "reverb"? (0..1), "beats"? (per bar, 4),
   "parts": [{"name", "body": male|female|child[:tweaks], "gain"?, "pan"? (-1..1), "notes": [[midi, beats], ...]
              (midi <= 0 is a rest), "lyrics": "...", "accent"?, "vibrato"?, "pressure"?, "tension"?, "fx"?,
              "source"? {breathiness, roughness, fry, drift, brightness}, "ring"? (0..1; the first sung part gets
              0.85 unless it says otherwise), "perform"? (true = the experimental singer's timing; off by default)}
             or {"name", "creature": seal|songbird|alligator|elephant, "params", "level", "gate", "attack",
                 "release", "decay", "glide"?, "notes": [[midi, beats, {settings}?], ...], "fx"?}],
   "levels"?: {part: dB against the first part}, "focus"?: {"on", "duck", "carve", "parts"?},
   "beat"?: [{"from": beat, "to": beat, "pattern": name or {sound: steps}}], "beat_gain"?,
   "piano"?: [[start beat, beats, midi], ...], "piano_gain"?, "backing"?: {"file", "gain"},
   "drum_hits"?: [[beat, sound (B K t tss m Pf), gain], ...],
   "lrc"?: [[beat, "line of words"], ...]}
"""

import os
import re
import sys
import json
import time
import wave
import shutil
import tempfile
import threading
import subprocess
import concurrent.futures as cf
from pathlib import Path

import numpy as np

FS = 48000
T0 = 0.3          # seconds before beat 0 (room for the consonants before the first note)
MIN_REST = 0.5    # a rest at least this long (beats) is where a sung part is cut into phrases
NO_WINDOW = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
LOW_PRIORITY = getattr(subprocess, 'BELOW_NORMAL_PRIORITY_CLASS', 0)


class Stopped(Exception):
    """The render was cancelled"""


# ---------------------------------------------------------------------------------------------------- chimera.exe
def _base():
    return Path(getattr(sys, '_MEIPASS', Path(__file__).parent))


def helper_path():
    """chimera.exe: unpacked next to the program in the built exe, in src\\ when run from source"""
    return _base() / 'chimera.exe'


def beat_dir():
    """CHIMERA's beatbox one-shots (kick B, snare K, hat t, open hat tss, crash kch, hum m, clap Pf), each hitting
    0.25 s into its file"""
    return _base() / 'chimera_beat'


def available():
    return helper_path().exists()


def workers_default():
    """Half the cores (at least 1, at most 8): fast, and the game keeps the other half"""
    return max(1, min(8, (os.cpu_count() or 4) // 2))


def run(args, timeout=300):
    """Run chimera.exe at below-normal priority; its printed output"""
    r = subprocess.run([str(helper_path())] + [str(a) for a in args], capture_output=True, stdin=subprocess.DEVNULL,
                       creationflags=NO_WINDOW | LOW_PRIORITY, timeout=timeout)
    if r.returncode:
        raise RuntimeError((r.stderr or r.stdout).decode('utf-8', 'replace').strip()[-400:] or 'chimera.exe failed')
    return r.stdout.decode('utf-8', 'replace')


def work_dir():
    """A fresh folder for one job's files (made new each time: Windows' temp clean-up can remove an old one)"""
    return tempfile.mkdtemp(prefix='tts_chimera_')


def read_wav(path):
    """A 16-bit WAV as float32 mono (channels averaged) and its rate"""
    with wave.open(str(path)) as w:
        rate, ch, width = w.getframerate(), w.getnchannels(), w.getsampwidth()
        raw = w.readframes(w.getnframes())
    if width != 2:
        raise ValueError(f"{path}: needs 16-bit audio")
    a = np.frombuffer(raw, dtype=np.int16).astype(np.float32) / 32768
    return a.reshape(-1, ch).mean(axis=1), rate


def read_wav_stereo(path):
    """A 48 kHz 16-bit WAV as (2, samples); mono is copied to both sides"""
    with wave.open(str(path)) as w:
        if w.getframerate() != FS or w.getsampwidth() != 2:
            raise ValueError(f"{path}: needs 16-bit 48 kHz audio")
        ch = w.getnchannels()
        a = np.frombuffer(w.readframes(w.getnframes()), dtype=np.int16).astype(np.float32) / 32768
    a = a.reshape(-1, ch).T
    return np.vstack([a, a]) if a.shape[0] == 1 else a[:2]


def write_wav(path, x, rate=FS):
    """x: (samples,) mono or (channels, samples); clipped to -1..1, written as 16-bit"""
    x = np.atleast_2d(np.asarray(x, dtype=np.float32))
    data = (np.clip(x.T, -1, 1) * 32767).astype(np.int16)
    with wave.open(str(path), 'wb') as w:
        w.setnchannels(x.shape[0])
        w.setsampwidth(2)
        w.setframerate(rate)
        w.writeframes(data.tobytes())


# ---------------------------------------------------------------------------------------------------- syllables
_syllable_cache = {}
_cache_lock = threading.Lock()


def syllables(text):
    """What CHIMERA sings for `text`: one syllable dict per sung note ({text, onset, nucleus, coda, wordEnd,
    phraseEnd, melisma?}); '-' or '~' as a word holds the vowel before it one more note"""
    text = ' '.join(clean_lyrics(text).split())
    if not text:
        return []
    with _cache_lock:
        if text in _syllable_cache:
            return json.loads(json.dumps(_syllable_cache[text]))
    out = json.loads(run(['syllables', text]))
    with _cache_lock:
        if len(_syllable_cache) > 4000:
            _syllable_cache.clear()
        _syllable_cache[text] = out
    return json.loads(json.dumps(out))


def clean_lyrics(text):
    """Lyrics as the front end should get them: no leading dashes (never an option), no control characters"""
    text = ''.join(c if c.isprintable() else ' ' for c in (text or ''))
    return re.sub(r'(^|\s)-{2,}', r'\1', text).strip()


def hold_syllable(prev):
    """A held note: the vowel of `prev` sung on (what '-' in lyrics gives)"""
    return {'text': '~', 'onset': [], 'nucleus': dict(prev['nucleus']), 'coda': [], 'melisma': True,
            'wordEnd': True, 'phraseEnd': False}


def _copy(syls):
    return [json.loads(json.dumps(s)) for s in syls]


def link(syls):
    """Help consonants survive quick notes, as singers do: d / b / g before a vowel-initial word are sung twice
    ("build it" -> "build-dit"), p t k s z f v th move across ("heave it up" -> "hea-vi-tup"; never sh), an s or z
    before another s is dropped, and a final l is the dark English l (a light one melts into the vowel).

    Two more, found by ear (2026-12-03): the voice hissed between words - "get that point" - and a hard
    sound sat inside "gotta".
    - A word-final p t k b d g right before another consonant is not released, as in running speech ("ge' tha'
      point"): its burst and puff of breath took up much of a quick note. It was picked by ear from seven
      versions ("almost all hiss gone"); a speech recogniser heard as many words as before (57.3% wrong either
      way on 24 sung test lines) - my own hiss measurements had not shown the problem at all.
    - A t between two vowels inside a word, before an unstressed vowel, is the soft American one ("gotta" ->
      "godda", "better" -> "bedder")."""
    out = _copy(syls)
    for s in out:
        for c in s['coda']:
            if c['ipa'] == 'l':
                c['ipa'] = 'ɫ'
    for a, b in zip(out, out[1:]):
        if (not a.get('wordEnd') and not a['coda'] and len(b['onset']) == 1 and b['onset'][0]['ipa'] == 't'
                and b['nucleus'].get('stress') != 1 and not b.get('melisma')):
            b['onset'][0]['ipa'] = 'd'
        if not a['coda'] or a.get('phraseEnd') or b.get('melisma'):
            continue
        last = a['coda'][-1]['ipa']
        if not b['onset']:
            if last in ('b', 'd', 'g'):
                b['onset'] = [dict(a['coda'][-1])]
            elif last in ('p', 't', 'k', 's', 'z', 'f', 'v', 'θ', 'ð'):
                b['onset'] = [a['coda'].pop()]
        elif last in ('p', 't', 'k', 'b', 'd', 'g'):
            a['coda'].pop()
        elif last in ('s', 'z') and b['onset'][0]['ipa'] in ('s', 'z', 'ʃ') and len(a['coda']) == 1:
            a['coda'].pop()
    return out


def southern(syls):
    """A generic Southern drawl: "I / my / time" -> "Ah / mah / tahm", "-ing" -> "-in'", a soft t inside a word ->
    d, e before n / m -> i"""
    out = []
    for i, s in enumerate(_copy(syls)):
        nuc = s['nucleus']
        if nuc['ipa'] in ('aɪ', 'aɪ̯'):
            nuc['ipa'] = 'a'
        if nuc['ipa'] == 'ɛ' and s['coda'] and s['coda'][0]['ipa'] in ('n', 'm'):
            nuc['ipa'] = 'ɪ'
        text = s.get('text', '').lower().strip(".,!?;:'")
        if text.endswith('ing') and s['coda'] and s['coda'][-1]['ipa'] == 'ŋ' and not nuc.get('stress'):
            s['coda'][-1]['ipa'] = 'n'
        if i > 0 and not syls[i - 1].get('wordEnd') and s['onset'] and s['onset'][0]['ipa'] == 't' \
                and not nuc.get('stress'):
            s['onset'][0]['ipa'] = 'd'
        out.append(s)
    return out


def strongman(syls):
    """A Russian-style accent kept to cues that stay clear: th -> z / t, "it" -> "eet", a rolled r after a
    consonant. (It used to harden word endings too - d -> t, z -> s - but then the voice stopped dead before the
    next word: measured on "stand behind", a 41-48 dB hole against 5-15 dB with the endings left alone, heard as
    running out of breath with the last letters missing.)"""
    swap = {'θ': 't', 'ð': 'z'}
    out = []
    for s in _copy(syls):
        for c in s['onset'] + s['coda']:
            c['ipa'] = swap.get(c['ipa'], c['ipa'])
        for k, c in enumerate(s['onset']):
            if c['ipa'] == 'ɹ' and k > 0:
                c['ipa'] = 'r'
        if s['nucleus']['ipa'] == 'ɪ':
            s['nucleus']['ipa'] = 'i'
        out.append(s)
    return out


def non_rhotic(syls):
    out = _copy(syls)
    for s in out:
        s['coda'] = [c for c in s['coda'] if c['ipa'] != 'ɹ']
    return out


def aussie(syls):
    out = non_rhotic(syls)
    for s in out:
        if s['nucleus']['ipa'] == 'eɪ':
            s['nucleus']['ipa'] = 'aɪ'
    return out


def french(syls):
    out = _copy(syls)
    for s in out:
        for c in s['onset'] + s['coda']:
            c['ipa'] = {'ð': 'z', 'θ': 's'}.get(c['ipa'], c['ipa'])
        if s['nucleus']['ipa'] == 'ɪ':
            s['nucleus']['ipa'] = 'i'
    return out


def scottish(syls):
    out = _copy(syls)
    for s in out:
        for c in s['coda']:
            if c['ipa'] == 'ɹ':
                c['ipa'] = 'ɾ'
    return out


_VOICED = set('bdgmnlɹwjvzðʒ') | {'dʒ'}


def mumble(syls):
    """Mumbled through a mask: each syllable keeps its note but becomes "mm", "hm", "muf" or "huh\""""
    out = _copy(syls)
    for s in out:
        if s['onset']:
            s['onset'] = [dict(s['onset'][0], ipa='m' if s['onset'][0]['ipa'] in _VOICED else 'h')]
        v = s['nucleus']['ipa']
        s['nucleus']['ipa'] = 'ʌ' if v in ('ɑ', 'æ', 'a', 'ʌ', 'aɪ', 'aʊ', 'ɔ', 'ɒ') else (
            'ʊ' if v in ('u', 'ʊ', 'oʊ', 'o', 'ɔɪ') else 'ə')
        if s['coda']:
            last = s['coda'][-1]
            s['coda'] = [dict(last, ipa='m' if last['ipa'] in ('m', 'n', 'ŋ') else 'f')]
    return out


ACCENTS = {
    'plain': lambda s: s,
    'clear': link,                         # the album's default: consonants carried over so short notes stay clear
    'southern': lambda s: link(southern(s)),
    'strongman': lambda s: link(strongman(s)),
    'boston': lambda s: link(non_rhotic(s)),
    'aussie': lambda s: link(aussie(s)),
    'french': lambda s: link(french(s)),
    'scottish': lambda s: link(scottish(s)),
    'mumble': mumble,
}
ACCENTS['link'] = link                     # the album files' names
ACCENTS['pyro'] = mumble

# ------------------------------------------------------------------ a singer's timing
# How long after each kind of onset the voice starts (s). Measured on la-Xah-la at 120 bpm: after p / t / k the
# vowel arrived 67 ms after the beat (the puff of air sat ON the beat), after s 40 ms, after l / d about 25 ms.
LAG = {'p': 0.065, 't': 0.065, 'k': 0.065, 'tʃ': 0.065, 's': 0.04, 'f': 0.04, 'ʃ': 0.04, 'θ': 0.04,
       'h': 0.025, 'l': 0.02, 'd': 0.02, 'ɹ': 0.02, 'w': 0.02, 'j': 0.02, 'g': 0.02, 'z': 0.03, 'v': 0.03, 'ð': 0.03,
       'dʒ': 0.04}
ONSET_SHARE = 0.4      # real singers' consonants take about 0.4 of the time between two vowels
LEAD_RING = 0.85       # the singer's formant on the lead (chimera.exe's "ring": the epilarynx narrowed)


def perform(syls, lag=True, share=ONSET_SHARE):
    """OFF by default. A speech recogniser scored the albums' lead vocals (4761 sung words): 38.1% heard wrong with
    CHIMERA's own timing, 39.9% with "voiceLag", 42.0% with "voiceLag" + "onsetShare" 0.4 - shorter consonants cost
    more than the fuller vowels gain. Kept for songs that ask for it ("perform": true).

    What a singer's timing does, written on the syllables (fields CHIMERA's planner reads; its English front end
    leaves them empty): "voiceLag" puts every vowel on its beat, "onsetShare" makes consonants shorten on quick
    notes so they stop eating the vowel (the album's fastest song: airy notes 13 -> 0 of 216)."""
    out = _copy(syls)
    for s in out:
        if s.get('melisma'):
            continue
        if lag and s['onset'] and 'voiceLag' not in s and LAG.get(s['onset'][-1]['ipa']):
            s['voiceLag'] = LAG[s['onset'][-1]['ipa']]
        if share and 'onsetShare' not in s:
            s['onsetShare'] = share
    return out


def tidy_breaths(notes, syls, bpm, shortest=0.5):
    """A comma asks for a breath, and the planner takes it out of that syllable's note. On a note shorter than half
    a second that left mostly hiss ("rock-ets," came out 80% air), so there the break is dropped."""
    out, k, spb = _copy(syls), 0, 60.0 / bpm
    for n in notes:
        if n[0] <= 0:
            continue
        if k < len(out) and out[k].get('phraseEnd') and n[1] * spb < shortest:
            out[k]['phraseEnd'] = False
        k += 1
    return out


# ---------------------------------------------------------------------------------------------------- chat text
_ONES = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve',
         'thirteen', 'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen']
_TENS = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety']
_ORDINAL = {'one': 'first', 'two': 'second', 'three': 'third', 'five': 'fifth', 'eight': 'eighth', 'nine': 'ninth',
            'twelve': 'twelfth'}
# chat words CHIMERA's dictionary doesn't have and would drop
SLANG = {'hmm': 'hum', 'hmmm': 'hum', 'shh': 'shush', 'pfft': 'pft', 'brr': 'burr', 'zzz': 'zee zee zee',
         'ppl': 'people', 'pls': 'please', 'plz': 'please', 'thx': 'thanks', 'ty': 'thank you', 'np': 'no problem',
         'gj': 'good job', 'wp': 'well played', 'nt': 'nice try', 'ez': 'easy', 'u': 'you', 'ur': 'your',
         'r': 'are', 'w': 'with', 'b4': 'before', 'gr8': 'great', 'k': 'okay', 'kk': 'okay', 'xd': 'ex dee'}

# Game words CHIMERA's dictionary lacks or reads wrongly ("uber" as "yoober", "medigun" as "med-eye-gun"), in the
# dictionary's own notation (ARPAbet; 1 = the stressed vowel, 2 = a lighter stress). say() hands them to the engine
# with each line; an engine older than the "words" field ignores them. Endings and joined words need no entry of
# their own where the engine reads them from these ("ubered", "ubercharge", "minicrits").
WORDS = {'uber': 'UW1 B ER0', 'medigun': 'M EH1 D IY0 G AH2 N', 'engie': 'EH1 N JH IY0', 'engi': 'EH1 N JH IY0',
         'engy': 'EH1 N JH IY0', 'jarate': 'JH AH0 R AA1 T IY0', 'natascha': 'N AH0 T AA1 SH AH0',
         'tomislav': 'T AA1 M IH0 S L AA2 V', 'kunai': 'K UW1 N AY2', 'vaccinator': 'V AE1 K S AH0 N EY2 T ER0',
         'merasmus': 'M ER0 AE1 Z M AH0 S', 'monoculus': 'M AH0 N AA1 K Y AH0 L AH0 S', 'gibus': 'G IH1 B AH0 S',
         'degreaser': 'D IY0 G R IY1 S ER0', 'pootis': 'P UW1 T IH0 S', 'newb': 'N UW1 B',
         'australium': 'AO0 S T R EY1 L IY0 AH0 M', 'kazotsky': 'K AH0 Z AA1 T S K IY0', 'intel': 'IH1 N T EH2 L',
         'teleporter': 'T EH1 L AH0 P AO2 R T ER0', 'tele': 'T EH1 L IY0', 'kritz': 'K R IH1 T S',
         'kritzkrieg': 'K R IH1 T S K R IY2 G', 'crit': 'K R IH1 T', 'sandvich': 'S AE1 N D V IH0 CH',
         'zatoichi': 'Z AA2 T OW0 IY1 CH IY0', 'phlog': 'F L AA1 G',
         'phlogistinator': 'F L OW0 JH IH1 S T AH0 N EY2 T ER0', 'axtinguisher': 'AE0 K S T IH1 NG G W IH0 SH ER0',
         'blutsauger': 'B L UW1 T S AW2 G ER0', 'shahanshah': 'SH AA1 HH AH0 N SH AA2',
         'bushwacka': 'B UH1 SH W AE2 K AH0', 'dalokohs': 'D AA1 L AH0 K OW2 Z', 'concheror': 'K AA1 NG K ER0 ER0',
         'machina': 'M AA1 K IH0 N AH0', 'amputator': 'AE1 M P Y AH0 T EY2 T ER0', 'trolldier': 'T R OW1 L JH ER0',
         'pybro': 'P AY1 B R OW2', 'invis': 'IH0 N V IH1 Z', 'decloak': 'D IY0 K L OW1 K',
         'noscope': 'N OW1 S K OW2 P', 'bhop': 'B IY1 HH AA2 P', 'bball': 'B IY1 B AO2 L',
         'telefrag': 'T EH1 L AH0 F R AE2 G', 'frag': 'F R AE1 G', 'mannhattan': 'M AE0 N HH AE1 T AH0 N',
         'mannrobics': 'M AE0 N R OW1 B IH0 K S', 'gaben': 'G EY1 B AH0 N', 'granary': 'G R EY1 N ER0 IY0',
         'nominate': 'N AA1 M AH0 N EY2 T', 'respawn': 'R IY1 S P AO2 N', 'spawn': 'S P AO1 N'}


def number_words(n):
    """1234 -> 'one thousand two hundred thirty four' (up to the billions)"""
    if n < 20:
        return _ONES[n]
    if n < 100:
        return _TENS[n // 10] + ('' if n % 10 == 0 else ' ' + _ONES[n % 10])
    if n < 1000:
        return _ONES[n // 100] + ' hundred' + ('' if n % 100 == 0 else ' ' + number_words(n % 100))
    for size, name in ((10 ** 9, 'billion'), (10 ** 6, 'million'), (1000, 'thousand')):
        if n >= size:
            return number_words(n // size) + ' ' + name + ('' if n % size == 0 else ' ' + number_words(n % size))
    return str(n)


def _ordinal(words):
    *head, last = words.split()
    if last in _ORDINAL:
        last = _ORDINAL[last]
    elif last.endswith('y'):
        last = last[:-1] + 'ieth'
    else:
        last += 'th'
    return ' '.join(head + [last])


def _number(m):
    text = m.group(0)
    try:
        if ':' in text:                                            # 3:30 -> three thirty, 10:05 -> ten oh five
            h, mi = text.split(':')
            mins = int(mi)
            tail = '' if mins == 0 else (' oh ' + _ONES[mins] if mins < 10 else ' ' + number_words(mins))
            return ' ' + number_words(int(h)) + tail + ' '
        if '.' in text:                                            # 2.5 -> two point five
            whole, frac = text.split('.')
            return ' ' + number_words(int(whole or 0)) + ' point ' + ' '.join(_ONES[int(d)] for d in frac) + ' '
        digits = text.replace(',', '')
        if len(digits) > 12:
            return ' ' + ' '.join(_ONES[int(d)] for d in digits) + ' '
        return ' ' + number_words(int(digits)) + ' '
    except (ValueError, IndexError):
        return ' ' + ' '.join(_ONES[int(d)] for d in re.sub(r'\D', '', text)) + ' '


# Stretched chat words ("guuuuuys", "nooooo", "yesssss"): the word is put back together and the stretched sound is
# held, the longer the more letters were typed (as DECtalk does)
HOLD_PER_LETTER = 0.085      # seconds held per extra letter
HOLD_MAX_WORD = 2.5          # the longest one word is held
HOLD_MAX_LINE = 7.0          # ... and all the words of one message together
HOLD_MARK = re.compile(r"([A-Za-z][A-Za-z']*)_h(\d\d)([vc])(\d+)")
# words written with a double letter that get stretched: "coooool" is cool, not col ("nooooo" is still no)
DOUBLES = set("cool good too noob see free need feel sweet yeet poop boom zoom soon mood food look book took door "
              "poor room moon loot shoot boot keep deep sleep meet feet beer queen green all ball call fall hall "
              "tall wall well hell bell sell tell kill bill fill hill pill still will ass boss loss miss kiss piss "
              "mess less stuff egg add odd butt boo woo moo oops whee geez jeez".split())
_STRETCH = re.compile(r'(.)\1{2,}')
_known_cache = {}


def known_words(words):
    """{word: True if CHIMERA's dictionary has it}. One run of chimera.exe for the words not asked about before;
    an engine without the "known" command (an older chimera.exe) knows nothing, and the plain spelling is kept."""
    with _cache_lock:
        ask = sorted({w for w in words if w not in _known_cache})
    if ask:
        try:
            flags = json.loads(run(['known'] + ask, timeout=20))
        except Exception:
            flags = []
        with _cache_lock:
            if len(_known_cache) > 4000:
                _known_cache.clear()
            for w, f in zip(ask, flags if len(flags) == len(ask) else [False] * len(ask)):
                _known_cache[w] = bool(f)
    with _cache_lock:
        return {w: _known_cache.get(w, False) for w in words}


def stretched_forms(low):
    """The ways a stretched word may have been spelled before it was stretched, plainest first:
    "heeeelllo" -> [(helo, runs), (hello, runs), (heelo, runs), (heello, runs)]; runs = [(index of the stretched
    letter in that spelling, letters kept, letters typed beyond them)], and with three letters kept for the chat
    words written that way ("hmmm", "zzz")"""
    runs = list(_STRETCH.finditer(low))
    if not runs:
        return []
    combos = [[k >> i & 1 for i in range(len(runs))] for k in range(1 << len(runs))] if len(runs) <= 3 else \
        [[0] * len(runs), [1] * len(runs)]
    combos.sort(key=sum)
    combos.append([2] * len(runs))
    out = []
    for combo in combos:
        form, marks, at = '', [], 0
        for m, extra in zip(runs, combo):
            form += low[at:m.start()]
            keep = 1 + extra
            marks.append((len(form), keep, len(m.group(0)) - keep))
            form += m.group(1) * keep
            at = m.end()
        out.append((form + low[at:], marks))
    return out


def unstretch(low, known=None):
    """A stretched word -> (how it is spelled, [(index, letters kept, extra letters)]); (low, []) if not stretched.
    `known` = {spelling: in the dictionary}; without it only the chat words and the DOUBLES list decide."""
    forms = stretched_forms(low)
    if not forms:
        return low, []
    known = known or {}
    for form, marks in forms:                                           # hmmmm -> hmm, zzzzz -> zzz
        if form in SLANG:
            return form, marks
    for form, marks in forms[:-1]:                                      # coooool -> cool
        if form in DOUBLES:
            return form, marks
    for form, marks in forms[:-1]:                                      # reallllly -> really (not "realy")
        if known.get(form):
            return form, marks
    return forms[0]


def _hold_mark(word, form, marks):
    """word + its hold mark ("guys_h30v5"): where in `form` the longest stretched run sits (percent), whether that
    letter is held as a vowel or as a consonant, and the extra letters typed in the whole word"""
    if not marks:
        return word
    index, keep, _ = max(marks, key=lambda m: m[2])
    letter = form[index]
    extra = sum(m[2] for m in marks)
    held_consonant = letter in 'szfvmnlrw' or (letter == 'y' and index == 0)
    at = min(99, int(100 * (index + keep / 2) / max(1, len(form))))
    return f"{word}_h{at:02d}{'c' if held_consonant else 'v'}{extra}"


def take_holds(text):
    """Text with hold marks -> (the plain text, [[word, where 0..1, seconds, 'v'|'c'], ...] in the order said)"""
    holds = []

    def plain(m):
        seconds = min(HOLD_MAX_WORD, HOLD_PER_LETTER * int(m.group(4)))
        holds.append([m.group(1).lower(), int(m.group(2)) / 100, round(seconds, 3), m.group(3)])
        return m.group(1)
    return HOLD_MARK.sub(plain, text), holds


def sung_syllables(text):
    """syllables() of chat text for singing, a stretched word held over more notes: the syllable with the stretched
    letter is followed by one held note (the same vowel on the next note, as '~' in lyrics) for every three extra
    letters, three at most - "knoooooow" is sung over three notes"""
    plain, holds = take_holds(speech_text(text, holds=True))
    syls = syllables(plain)
    if not holds:
        return syls
    words, start = [], 0                                               # (first syllable, one past the last) per word
    for i, s in enumerate(syls):
        if s.get('wordEnd'):
            words.append((start, i + 1))
            start = i + 1

    def letters(t):
        return re.sub(r'[^a-z]', '', t.lower())
    extra, at = {}, 0                                                  # syllable index -> held notes after it
    for word, where, seconds, _ in holds:
        hit = next((k for k in range(at, len(words))
                    if letters(''.join(x['text'] for x in syls[words[k][0]:words[k][1]])) == letters(word)), None)
        if hit is None:
            continue
        at = hit + 1
        a, b = words[hit]
        total, run, target = sum(len(syls[i]['text']) for i in range(a, b)) or 1, 0, b - 1
        for i in range(a, b):                                          # the syllable the stretched letter is in
            run += len(syls[i]['text'])
            if where * total < run:
                target = i
                break
        extra[target] = min(3, max(1, round(seconds / (3 * HOLD_PER_LETTER))))
    out = []
    for i, s in enumerate(syls):
        out.append(s)
        for _ in range(extra.get(i, 0)):
            out.append(dict(hold_syllable(s), wordEnd=bool(s.get('wordEnd'))))
        if extra.get(i):                                               # the phrase ends on the last held note
            out[-1]['phraseEnd'], s['phraseEnd'] = bool(s.get('phraseEnd')), False
    return out


def speech_text(text, holds=False):
    """Chat text as CHIMERA can say it. Its English dictionary silently drops what it can't read (numbers, 'gg',
    'brb', 'xD'), so: numbers become words, letters-and-digits are split ("2fort" -> "two fort"), and words with no
    vowel are spelled letter by letter ("gg" -> "g g") unless they're common chat words (pls -> please).
    Stretched words are put back together ("guuuuuys" -> "guys"); with holds=True each keeps a mark for say()
    ("guys_h30v5": hold the sound 30% into the word, a vowel, five extra letters) - take_holds() removes them."""
    text = (text or '').replace('’', "'")
    text = re.sub(r'https?://\S+|www\.\S+', ' link ', text)
    text = text.replace('&', ' and ').replace('%', ' percent ').replace('@', ' at ').replace('+', ' plus ')
    text = re.sub(r'\$\s?(\d[\d,]*(?:\.\d+)?)', r'\1 dollars', text)
    text = re.sub(r'\b(\d{1,9})(st|nd|rd|th)\b', lambda m: ' ' + _ordinal(number_words(int(m.group(1)))) + ' ', text)
    text = re.sub(r'(?<=[A-Za-z])(?=\d)|(?<=\d)(?=[A-Za-z])', ' ', text)           # 2fort -> 2 fort, tf2 -> tf 2
    text = re.sub(r'\d+:\d\d|\d[\d,]*\.\d+|\d[\d,]*', _number, text)

    stretched = {w.lower() for w in re.findall(r"[A-Za-z][A-Za-z']*", text) if _STRETCH.search(w.lower())}
    known = {}
    if stretched:                                                      # one look in the dictionary for them all
        forms = {f for w in stretched if w not in SLANG for f, _ in stretched_forms(w)[:-1]}
        known = known_words(sorted(forms)) if forms else {}

    def word(m):
        w = m.group(0)
        low = w.lower()
        if low in SLANG:
            return SLANG[low]
        marks = []
        if _STRETCH.search(low):                                       # loooool -> lol, nooooo -> no, coooool -> cool
            low, marks = unstretch(low, known)
            w = low
            if low in SLANG:
                said = SLANG[low].split()
                if not holds or not re.search(r'[aeiouy]', said[-1]):
                    return ' '.join(said)
                return ' '.join(said[:-1] + [_hold_mark(said[-1], low, marks)])
        if not re.search(r'[aeiouy]', low):                            # gg, brb, xD, wtf: letter by letter
            return ' '.join(low)
        return _hold_mark(w, low, marks) if holds else w
    text = re.sub(r"[A-Za-z][A-Za-z']*", word, text)
    text = re.sub(r"[^\w\s.,!?;:'\-]", ' ', text)
    text = re.sub(r'(?<!\w)-+|-+(?!\w)', ' ', text)                    # no stray dashes
    text = ' '.join(text.split())
    if holds:                                                          # a message is held HOLD_MAX_LINE s at most
        total = sum(min(HOLD_MAX_WORD, HOLD_PER_LETTER * int(m.group(4))) for m in HOLD_MARK.finditer(text))
        if total > HOLD_MAX_LINE:
            k = HOLD_MAX_LINE / total
            text = HOLD_MARK.sub(lambda m: f"{m.group(1)}_h{m.group(2)}{m.group(3)}"
                                           f"{max(1, int(min(int(m.group(4)), HOLD_MAX_WORD / HOLD_PER_LETTER) * k))}", text)
    return text


def say(text, spec, folder):
    """Speak `text` (already cleaned; it may carry hold marks from speech_text(holds=True)) with spec {body, f0,
    rate, accent, rise (how high a question's last vowel climbs, x the pitch), source, tail} -> float32 mono at
    48 kHz"""
    stem = os.path.join(folder, f"say_{threading.get_ident()}_{time.perf_counter_ns()}")
    job = {k: v for k, v in spec.items() if k in ('body', 'f0', 'rate', 'accent', 'rise', 'source', 'tail')}
    job['text'], hold = take_holds(text)
    if hold:
        job['hold'] = hold
    job['words'] = WORDS
    with open(stem + '.json', 'w', encoding='utf-8') as f:
        json.dump(job, f)
    try:
        run(['render', 'say', stem + '.json', stem], timeout=120)
        audio, _ = read_wav(stem + '.wav')
        return audio
    finally:
        for ext in ('.json', '.wav'):
            try:
                os.remove(stem + ext)
            except OSError:
                pass


# ---------------------------------------------------------------------------------------------------- effects
def convolve(x, h):
    """x convolved with h by overlap-add in blocks (fast and light on memory), same length as x, h's delay kept"""
    x = np.asarray(x, dtype=np.float32)
    n, m = len(x), len(h)
    if n == 0:
        return x
    block = 1 << max(15, int(np.ceil(np.log2(m))) + 1)
    size = 1 << int(np.ceil(np.log2(block + m - 1)))
    H = np.fft.rfft(h, size)
    out = np.zeros(n + size, dtype=np.float32)
    for start in range(0, n, block * 16):
        chunk = x[start:start + block * 16]
        k = -(-len(chunk) // block)
        padded = np.zeros(k * block, dtype=np.float32)
        padded[:len(chunk)] = chunk
        Y = np.fft.irfft(np.fft.rfft(padded.reshape(k, block), size, axis=1) * H, size, axis=1)
        for j in range(k):
            a = start + j * block
            out[a:a + size] += Y[j]
    return out[:n + m - 1]


def _lowpass_taps(hz, taps):
    k = np.arange(taps) - (taps - 1) / 2
    h = np.sinc(2 * hz / FS * k) * np.blackman(taps)
    return h / h.sum()


def lowpass(x, hz, taps=511):
    """linear-phase low-pass at `hz`"""
    if hz >= FS / 2 - 100:
        return x
    y = convolve(x, _lowpass_taps(hz, taps))
    d = (taps - 1) // 2
    return y[d:d + len(x)]


def highpass(x, hz, taps=None):
    """linear-phase high-pass at `hz` (a longer filter for low frequencies)"""
    taps = taps or (2047 if hz < 400 else 1023)
    h = -_lowpass_taps(hz, taps)
    h[(taps - 1) // 2] += 1
    y = convolve(x, h)
    d = (taps - 1) // 2
    return y[d:d + len(x)]


_ir_cache = {}


def reverb(x, amount, size=0.35):
    """A small room (or a big hall with size ~1.0): decaying noise, darker each echo, mixed in at `amount`"""
    if amount <= 0:
        return x
    key = round(size, 3)
    if key not in _ir_cache:
        rng = np.random.default_rng(7)
        n = int(min(4.0, 1.6 * max(1.0, size / 0.35)) * FS)
        t = np.arange(n) / FS
        ir = rng.standard_normal(n) * np.exp(-t / size)
        ir = np.convolve(ir, np.ones(24) / 24, mode='same')
        ir[:int(0.02 * FS)] = 0
        _ir_cache[key] = (ir / np.sqrt((ir ** 2).sum())).astype(np.float32)
    wet = convolve(x, _ir_cache[key])[:len(x)]
    return (1 - amount) * x + amount * wet


def apply_fx(x, fx, bpm=120.0):
    """Effects on a mono track, in this order: {"highpass": Hz, "lowpass": Hz, "drive": amount, "crush": {"bits",
    "rate"}, "ring": {"hz", "mix"}, "tremolo": {"hz", "depth"}, "comb": {"ms", "feedback"} (metallic, robot),
    "echo": {"beats" or "seconds", "feedback", "mix"}, "reverb": amount, "room": size}"""
    if not fx:
        return x
    x = np.asarray(x, dtype=np.float32)
    if fx.get('highpass'):
        x = highpass(x, fx['highpass'])
    if fx.get('lowpass'):
        x = lowpass(x, fx['lowpass'])
    if fx.get('drive'):
        peak = max(1e-9, float(np.abs(x).max()))
        x = np.tanh(fx['drive'] * x / peak) / np.tanh(fx['drive']) * peak
    if fx.get('crush'):
        c, peak = fx['crush'], max(1e-9, float(np.abs(x).max()))
        hold = max(1, int(round(FS / c.get('rate', FS))))
        if hold > 1:
            x = np.repeat(x[::hold], hold)[:len(x)]
        q = 2 ** (c.get('bits', 16) - 1)
        x = np.round(x / peak * q) / q * peak
    t = np.arange(len(x)) / FS
    if fx.get('ring'):
        r = fx['ring']
        x = x * (1 - r.get('mix', 0.5) + r.get('mix', 0.5) * np.sin(2 * np.pi * r['hz'] * t))
    if fx.get('tremolo'):
        r = fx['tremolo']
        x = x * (1 - r.get('depth', 0.5) * 0.5 * (1 + np.sin(2 * np.pi * r['hz'] * t)))
    if fx.get('comb'):
        c = fx['comb']
        d = max(1, int(c.get('ms', 6) * FS / 1000))
        y = x.copy()
        g = c.get('feedback', 0.5)
        for k in range(1, 7):                         # a short feedback comb: x + g x[n-d] + g^2 x[n-2d] ...
            if k * d >= len(x):
                break
            y[k * d:] += (g ** k) * x[:len(x) - k * d]
        x = y / (1 + g)
    if fx.get('echo'):
        e = fx['echo']
        secs = e['seconds'] if 'seconds' in e else e.get('beats', 0.75) * 60 / bpm
        d = max(1, int(secs * FS))
        tail = int(d * 6)
        x = np.concatenate([x, np.zeros(tail, dtype=np.float32)])
        wet, gain = np.zeros_like(x), 1.0
        for k in range(1, 9):
            if k * d >= len(x):
                break
            wet[k * d:] += gain * x[:len(x) - k * d]
            gain *= e.get('feedback', 0.35)
        x = x + e.get('mix', 0.3) * wet
    if fx.get('reverb'):
        x = np.concatenate([x, np.zeros(int(0.8 * FS * max(1.0, fx.get('room', 0.35) / 0.35)), dtype=np.float32)])
        x = reverb(x, fx['reverb'], fx.get('room', 0.35))
    return x.astype(np.float32)


# Effects for voices and instruments (the TTS voices and the studio share these)
FX_PRESETS = {
    'None': {},
    'Robot': {'ring': {'hz': 55, 'mix': 0.55}, 'comb': {'ms': 5, 'feedback': 0.45}},
    'Radio': {'highpass': 350, 'lowpass': 3300, 'drive': 2.5},
    'Megaphone': {'highpass': 600, 'lowpass': 3000, 'drive': 5.0},
    'Telephone': {'highpass': 400, 'lowpass': 3200, 'crush': {'bits': 8, 'rate': 8000}},
    '8-bit': {'crush': {'bits': 5, 'rate': 11025}},
    'Alien': {'ring': {'hz': 420, 'mix': 0.35}, 'tremolo': {'hz': 7, 'depth': 0.3}},
    'Echo': {'echo': {'seconds': 0.28, 'feedback': 0.35, 'mix': 0.35}},
    'Hall': {'reverb': 0.3, 'room': 0.9},
    'Cave': {'echo': {'seconds': 0.18, 'feedback': 0.4, 'mix': 0.3}, 'reverb': 0.35, 'room': 1.2},
    'Ghost': {'reverb': 0.4, 'room': 1.4, 'tremolo': {'hz': 4.5, 'depth': 0.25}},
    'Underwater': {'lowpass': 700, 'tremolo': {'hz': 3, 'depth': 0.35}},
    'Distorted': {'drive': 6.0, 'lowpass': 7000},
}


def fit_level(x, target_rms=0.09, peak=0.92):
    """Bring speech to a steady loudness (RMS of its louder frames) without passing `peak`"""
    x = np.asarray(x, dtype=np.float32)
    if not len(x) or float(np.abs(x).max()) <= 1e-6:
        return x
    frames = x[:len(x) // 960 * 960].reshape(-1, 960) if len(x) >= 960 else x[None, :]
    r = np.sqrt((frames ** 2).mean(axis=1))
    loud = r[r > r.max() * 0.1]
    rms = float(np.sqrt((loud ** 2).mean())) if len(loud) else float(r.max())
    g = target_rms / max(1e-9, rms)
    g = min(g, peak / max(1e-9, float(np.abs(x).max())))
    return x * g


# ---------------------------------------------------------------------------------------------------- music helpers
NOTE = {'C': 0, 'D': 2, 'E': 4, 'F': 5, 'G': 7, 'A': 9, 'B': 11}
QUALITY = {'': (0, 4, 7), 'm': (0, 3, 7), '7': (0, 4, 7, 10), 'm7': (0, 3, 7, 10), 'maj7': (0, 4, 7, 11),
           'sus4': (0, 5, 7), 'sus2': (0, 2, 7), 'dim': (0, 3, 6), '6': (0, 4, 7, 9), 'm6': (0, 3, 7, 9),
           '5': (0, 7)}


def pitch(name):
    """'E4' / 'F#3' / 'Bb4' -> MIDI; 'r' -> 0"""
    if name in ('r', 'R', '-', '0'):
        return 0
    m = re.fullmatch(r'([A-Ga-g])([#b]?)(-?\d)', name.strip())
    if not m:
        raise ValueError(f"not a note: {name!r} (write C4, F#3, Bb4 or r for a rest)")
    return 12 * (int(m.group(3)) + 1) + NOTE[m.group(1).upper()] + {'#': 1, 'b': -1, '': 0}[m.group(2)]


def note_name(midi):
    names = ['C', 'C#', 'D', 'Eb', 'E', 'F', 'F#', 'G', 'Ab', 'A', 'Bb', 'B']
    m = int(round(midi))
    return f"{names[m % 12]}{m // 12 - 1}" if m > 0 else 'r'


def chord(name):
    """'F#m7' -> (pitch classes, root pitch class)"""
    m = re.fullmatch(r'([A-G])([#b]?)(.*)', name.strip())
    if not m or m.group(3) not in QUALITY:
        raise ValueError(f"not a chord: {name!r}")
    root = (NOTE[m.group(1)] + {'#': 1, 'b': -1, '': 0}[m.group(2)]) % 12
    return {(root + i) % 12 for i in QUALITY[m.group(3)]}, root


def transpose_chord(name, k):
    if not k:
        return name
    m = re.fullmatch(r'([A-G])([#b]?)(.*)', name.strip())
    names = ['C', 'C#', 'D', 'Eb', 'E', 'F', 'F#', 'G', 'Ab', 'A', 'Bb', 'B']
    root = (NOTE[m.group(1)] + {'#': 1, 'b': -1, '': 0}[m.group(2)] + k) % 12
    return names[root] + m.group(3)


def parse_tune(text):
    """'A4:1 C5:.5 r:.5 E5:2' (note:beats, r = rest, | bar lines ignored) -> [[midi, beats], ...]"""
    out = []
    for tok in text.replace('|', ' ').split():
        if ':' not in tok:
            raise ValueError(f"{tok!r}: write each note as NOTE:BEATS, e.g. C4:1 or r:.5")
        p, b = tok.split(':', 1)
        beats = float(b)
        if not 0 < beats <= 64:
            raise ValueError(f"{tok!r}: beats must be more than 0")
        out.append([pitch(p), beats])
    return out


def low_root(name, base=33):
    """the chord's root in the octave from `base` up (33 = A1)"""
    return base + (chord(name)[1] - base) % 12


def tones(name, base=57, n=3):
    """the chord's notes upward from `base`"""
    pcs, _ = chord(name)
    t = sorted(base + (pc - base) % 12 for pc in pcs)
    while len(t) < n:
        t.append(t[len(t) - 3 if len(t) >= 3 else 0] + 12)
    return t[:n]


# ---------------------------------------------------------------------------------------------------- instruments
SEAL = {'pulse': 0.0, 'rough': 0.0}
# CHIMERA's animals played as synths (seal: in tune +-3 cents A1-C5; songbird: +-5 cents from A4 up; alligator:
# +-17 cents A1-A2 only with chaos 0), and voices singing one syllable on every note
INSTRUMENTS = {
    'Synth bass':      dict(creature='seal', params=dict(SEAL, bright=0.8, mouth=0.6), level=2.0, gate=0.7,
                            release=0.02, range=(28, 60)),
    'Pluck bass':      dict(creature='seal', params=dict(SEAL, bright=0.6, mouth=0.5), level=2.0, gate=0.9,
                            decay=0.35, release=0.06, range=(28, 60)),
    'Sub bass':        dict(creature='alligator', params={'chaos': 0.0, 'mouth': 0.02}, level=0.5, gate=0.9,
                            release=0.05, range=(28, 45)),
    'Synth pad':       dict(creature='seal', params=dict(SEAL, bright=0.35), level=2.0, gate=0.97, attack=0.03,
                            release=0.2, range=(45, 72)),
    'Synth lead':      dict(creature='seal', params=dict(SEAL, bright=0.9, mouth=0.5), level=2.0, gate=0.9,
                            release=0.06, range=(45, 76)),
    'Acid lead':       dict(creature='seal', params=dict(SEAL, bright=1.0, mouth=0.8), level=2.0, gate=0.85,
                            release=0.04, range=(45, 76)),
    'Clean guitar':    dict(creature='seal', params=dict(SEAL, bright=0.95, mouth=0.7), level=2.0, gate=0.9,
                            decay=0.3, release=0.06, range=(40, 76)),
    'Overdrive guitar': dict(creature='seal', params=dict(SEAL, bright=1.0, mouth=0.85, pressure=14.0), level=2.5,
                             gate=0.9, release=0.04, fx={'drive': 3.0, 'lowpass': 6000}, range=(40, 76)),
    'Lead guitar':     dict(creature='seal', params=dict(SEAL, bright=1.0, mouth=0.85, pressure=14.0), level=2.5,
                            gate=1.0, release=0.05, glide=True, fx={'drive': 3.5, 'lowpass': 6500},
                            technique='guitar', range=(52, 79)),
    'Bugle':           dict(creature='seal', params=dict(SEAL, bright=1.0, mouth=0.9, pressure=14.0), level=2.0,
                            gate=0.88, attack=0.02, release=0.04, fx={'lowpass': 5000}, range=(48, 76)),
    'Harmonica':       dict(creature='seal', params={'pulse': 0.35, 'pulseRate': 6.0, 'rough': 0.0, 'bright': 0.7,
                                                     'mouth': 0.4}, level=2.0, gate=0.92, attack=0.03, release=0.08,
                            range=(55, 79)),
    'Wobble synth':    dict(creature='seal', params={'pulse': 1.0, 'pulseRate': 16.0, 'rough': 0.0}, level=2.0,
                            gate=0.9, release=0.05, range=(36, 72)),
    'Theremin':        dict(creature='seal', params={'pulse': 0.0, 'rough': 0.0, 'bright': 0.25, 'mouth': 0.3},
                            level=2.0, glide=True, gate=1.0, attack=0.08, release=0.25, technique='theremin',
                            range=(55, 84)),
    'Bagpipe chanter': dict(creature='seal', params=dict(SEAL, bright=1.0, mouth=0.75), level=2.0, gate=0.97,
                            release=0.02, technique='grace', range=(55, 81)),
    'Balalaika':       dict(creature='seal', params=dict(SEAL, bright=0.9, mouth=0.6), level=2.0, gate=0.55,
                            decay=0.12, release=0.05, fx={'highpass': 180}, technique='tremolo', range=(48, 79)),
    'Chip arp':        dict(creature='songbird', params={'voices': 0.0, 'drive': 0.8}, level=1.5, gate=0.6,
                            release=0.03, range=(69, 96)),
    'Whistle':         dict(creature='songbird', params={'voices': 0.0, 'drive': 0.0}, level=1.5, gate=0.92,
                            attack=0.02, release=0.06, range=(69, 96)),
    'Chime':           dict(creature='songbird', params={'voices': 0.5, 'interval': 12.0, 'drive': 0.3}, level=1.5,
                            gate=0.85, release=0.04, range=(69, 96)),
    'Music box':       dict(creature='songbird', params={'voices': 0.0, 'drive': 0.0}, level=1.5, gate=0.95,
                            decay=0.3, release=0.08, range=(69, 96)),
    'Didgeridoo':      dict(creature='alligator', params={'chaos': 0.08, 'mouth': 0.1, 'nostrils': 0.3}, level=0.5,
                            gate=1.0, release=0.15, range=(33, 45)),
    'Doo horns':       dict(body='male', syllable='doo', vibrato=4, range=(43, 67)),
    'Bah horns':       dict(body='male', syllable='bah', vibrato=4, range=(43, 67)),
    'Ooh choir':       dict(body='female', syllable='ooh', vibrato=12, range=(57, 79)),
    'Ah choir':        dict(body='male', syllable='ah', vibrato=8, range=(45, 67)),
    'Hum':             dict(body='male', syllable='noom', vibrato=4, range=(40, 62)),
}


def fit_range(midi, rng):
    """move a note by octaves into an instrument's range"""
    if midi <= 0 or not rng:
        return midi
    lo, hi = rng
    while midi < lo:
        midi += 12
    while midi > hi:
        midi -= 12
    return midi


def guitar_lead(notes, bpm):
    """A melody played like a lead guitar: a held note bends up into pitch from a step below or gets vibrato, and
    a jump of up to a fifth slides (CHIMERA's plugin is played this way from MPE controllers; here it's written out
    as fractional notes)"""
    out, prev = [], None
    step = 1 / 6
    for i, n in enumerate(notes):
        midi, beats = n[0], n[1]
        if midi <= 0:
            out.append([0, beats])
            prev = None
            continue
        used = 0.0
        if prev and 0 < abs(midi - prev) <= 7 and beats >= 0.5:          # slide from the last note
            k = max(2, int(abs(midi - prev) * 2))
            dur = min(0.25, beats / 3)
            for j in range(1, k + 1):
                out.append([prev + (midi - prev) * j / k, dur / k, {'gate': 1.0}])
            used = dur
        elif beats >= 1.0 and i % 2 == 0:                                   # bend up a whole step into the note
            dur = min(0.33, beats / 3)
            for j in range(4):
                out.append([midi - 2 + 2 * (j + 1) / 4, dur / 4, {'gate': 1.0}])
            used = dur
        j, vib = 0, beats >= 1.0
        while used < beats - 1e-9:
            d = min(step, beats - used)
            wobble = 0.25 * (1 if j % 2 else -1) if vib and used > 0.4 else 0.0
            out.append([midi + wobble, d, {'gate': 1.0}])
            used += d
            j += 1
        out[-1][2] = {'gate': 0.85}
        prev = midi
    return out


def theremin(notes, slide=0.25, wobble=0.3, step=1 / 6):
    """each note slides from the last in small steps, then wobbles +-`wobble` semitone"""
    out, prev = [], None
    for n in notes:
        if n[0] <= 0:
            out.append([0, n[1]])
            prev = None
            continue
        used = 0.0
        if prev is not None and abs(n[0] - prev) > 0.1 and n[1] > slide * 2:
            k = max(2, int(abs(n[0] - prev) * 2))
            for j in range(1, k + 1):
                out.append([prev + (n[0] - prev) * j / k, slide / k, {'gate': 1.0}])
            used = slide
        j = 0
        while used < n[1] - 1e-9:
            d = min(step, n[1] - used)
            out.append([n[0] + (wobble if j % 2 else -wobble) * (j > 0), d, {'gate': 1.0}])
            used += d
            j += 1
        prev = n[0]
    return out


def graced(notes, grace=None, length=1 / 16):
    """bagpipe grace notes: a flick from high G before every note"""
    out = []
    for n in notes:
        if n[0] > 0 and n[1] > 2 * length:
            g = grace or (n[0] + 7 if n[0] + 7 <= 84 else n[0] + 2)
            out += [[g, length, {'gate': 1.0}], [n[0], n[1] - length] + list(n[2:])]
        else:
            out.append(list(n))
    return out


def tremolo_picked(notes, rate=0.25, gate=0.55):
    """each note picked over and over (balalaika, mandolin)"""
    out = []
    for n in notes:
        if n[0] > 0:
            k = max(1, int(round(n[1] / rate)))
            out += [[n[0], n[1] / k, {'gate': gate}] for _ in range(k)]
        else:
            out.append([0, n[1]])
    return out


def play_with_technique(notes, inst, bpm):
    t = inst.get('technique')
    if t == 'guitar':
        return guitar_lead(notes, bpm)
    if t == 'theremin':
        return theremin(notes)
    if t == 'grace':
        return graced(notes)
    if t == 'tremolo':
        return tremolo_picked(notes)
    return [list(n) for n in notes]


def instrument_part(name, inst, notes, bpm, gain=1.0, pan=0.0, fx=None):
    """A song part for an instrument from INSTRUMENTS playing `notes` (moved into its range)"""
    notes = [[fit_range(n[0], inst.get('range')) if n[0] > 0 else 0, n[1]] + list(n[2:]) for n in notes]
    notes = play_with_technique(notes, inst, bpm)
    part = {'name': name, 'gain': gain, 'pan': pan, 'notes': notes}
    if inst.get('creature'):
        part.update({k: v for k, v in inst.items() if k in ('creature', 'params', 'level', 'gate', 'attack',
                                                             'release', 'decay', 'glide')})
    else:
        sounding = sum(1 for n in notes if n[0] > 0)
        part.update(body=inst['body'], vibrato=inst.get('vibrato', 6),
                    lyrics=' '.join([inst['syllable']] * sounding))
        if inst.get('pressure'):
            part['pressure'] = inst['pressure']
    merged = dict(inst.get('fx') or {})
    merged.update(fx or {})
    if merged:
        part['fx'] = merged
    return part


# Patterns: notes made from a chord timeline [(chord, beats), ...]
def pattern_notes(style, chords, voice=0, base=None):
    out = []
    for name, beats in chords:
        if not name or name == 'N':
            out.append([0, beats])
            continue
        if style.startswith('bass'):
            r = low_root(name, base or 33)
            kind = style.split()[-1]
            if kind == 'root':
                out.append([r, beats])
            elif kind == 'pulse':
                k = max(1, int(round(beats * 2)))
                out += [[r, beats / k] for _ in range(k)]
            elif kind == 'octaves':
                k = max(1, int(round(beats * 2)))
                out += [[r if e % 2 == 0 else r + 12, beats / k] for e in range(k)]
            elif kind == 'boom':
                k = max(1, int(round(beats)))
                out += [[r if b % 2 == 0 else r + 7, beats / k] for b in range(k)]
            elif kind == 'walk':
                pcs = sorted((pc - chord(name)[1]) % 12 for pc in chord(name)[0])
                walk = [r, r + (pcs[1] if len(pcs) > 1 else 4), r + 7, r + 12]
                k = max(1, int(round(beats)))
                out += [[walk[b % 4], beats / k] for b in range(k)]
            else:
                out.append([r, beats])
        elif style == 'pad':
            out.append([tones(name, base or 57)[voice], beats])
        elif style == 'strum':                           # one chord note per part, hit on every beat
            k = max(1, int(round(beats)))
            out += [[tones(name, base or 55)[voice], beats / k, {'gate': 0.8}] for _ in range(k)]
        elif style == 'arp':
            t3 = tones(name, base or 69)
            cyc = [t3[0], t3[1], t3[2], t3[0] + 12, t3[2], t3[1]]
            k = max(1, int(round(beats * 2)))
            out += [[cyc[e % len(cyc)], beats / k] for e in range(k)]
        elif style == 'power':                           # palm-muted chugs on the root
            k = max(1, int(round(beats * 2)))
            out += [[low_root(name, base or 40) + 7 * voice, beats / k, {'gate': 0.5}] for _ in range(k)]
        elif style == 'drone':
            out.append([low_root(name, base or 45), beats])
        else:
            raise ValueError(f"unknown pattern {style}")
    return out


# A band: (part name, instrument, pattern, voice, level dB vs the lead, pan)
BANDS = {
    'A cappella': [],
    'Choir': [('ooh1', 'Ooh choir', 'pad', 1, -16, -0.35), ('ooh2', 'Ooh choir', 'pad', 2, -16, 0.35),
              ('doo', 'Doo horns', 'bass root', 0, -12, 0.0)],
    'Synth band': [('bass', 'Synth bass', 'bass octaves', 0, -9, 0.0), ('pad0', 'Synth pad', 'pad', 0, -17, -0.35),
                   ('pad1', 'Synth pad', 'pad', 1, -17, 0.35), ('pad2', 'Synth pad', 'pad', 2, -17, 0.0),
                   ('arp', 'Chip arp', 'arp', 0, -15, 0.4)],
    'Rock band': [('bass', 'Pluck bass', 'bass pulse', 0, -9, 0.0), ('gtr0', 'Overdrive guitar', 'power', 0, -15, -0.45),
                  ('gtr1', 'Overdrive guitar', 'power', 1, -15, 0.45)],
    'Acoustic': [('bass', 'Pluck bass', 'bass boom', 0, -10, 0.0), ('gtr0', 'Clean guitar', 'strum', 0, -18, -0.4),
                 ('gtr1', 'Clean guitar', 'strum', 1, -18, 0.4), ('gtr2', 'Clean guitar', 'strum', 2, -18, 0.0)],
    'Folk': [('bass', 'Pluck bass', 'bass boom', 0, -10, 0.0), ('bal', 'Balalaika', 'arp', 0, -16, 0.35),
             ('drone', 'Synth pad', 'drone', 0, -20, -0.3)],
    'Music box': [('box', 'Music box', 'arp', 0, -12, 0.25), ('hum', 'Hum', 'bass root', 0, -16, -0.2)],
    'Chiptune': [('bass', 'Synth bass', 'bass octaves', 0, -9, 0.0), ('arp', 'Chip arp', 'arp', 0, -12, 0.3),
                 ('chime', 'Chime', 'pad', 2, -18, -0.3)],
    'Spooky': [('organ0', 'Synth pad', 'pad', 0, -15, -0.35), ('organ1', 'Synth pad', 'pad', 1, -15, 0.35),
               ('bass', 'Pluck bass', 'bass walk', 0, -11, 0.0), ('ghost', 'Ooh choir', 'pad', 2, -18, 0.2)],
}
BAND_BEATS = {'A cappella': None, 'Choir': None, 'Synth band': 'four', 'Rock band': 'rock', 'Acoustic': 'half',
              'Folk': 'stomp', 'Music box': None, 'Chiptune': 'four', 'Spooky': 'half'}
BAND_FX = {'Spooky': {'organ0': {'tremolo': {'hz': 6.0, 'depth': 0.18}, 'drive': 1.2},
                      'organ1': {'tremolo': {'hz': 6.0, 'depth': 0.18}, 'drive': 1.2}}}


def band_parts(band, chords, bpm):
    """The parts of a BANDS entry following a chord timeline, plus their levels"""
    parts, levels = [], {}
    for name, inst_name, style, voice, level, pan in BANDS.get(band, []):
        inst = INSTRUMENTS[inst_name]
        notes = pattern_notes(style, chords, voice)
        parts.append(instrument_part(name, inst, notes, bpm, pan=pan, fx=BAND_FX.get(band, {}).get(name)))
        levels[name] = level
    return parts, levels


# ---------------------------------------------------------------------------------------------------- drums
KIT = ('B', 'K', 't', 'tss', 'm', 'Pf')      # the crash (kch) is left out: its hiss covers a singer's first word
GRID = {  # sound: 16 steps per 4/4 bar ('x' full, 'o' soft, '.' nothing); other bars use beats*4 steps
    'rock':   {'B': 'x.......x.x.....', 'K': '....x.......x...', 't': 'x.x.x.x.x.x.x.x.'},
    'punk':   {'B': 'x...x...x...x...', 'K': '....x.......x...', 't': 'xoxoxoxoxoxoxoxo'},
    'four':   {'B': 'x...x...x...x...', 'K': '....x.......x...', 't': '..x...x...x...x.'},
    'half':   {'B': 'x.........x.....', 'K': '........x.......', 't': 'x...x...x...x...'},
    'hats':   {'t': 'x.o.x.o.x.o.x.o.', 'B': 'x...............'},
    'brush':  {'t': 'o.oo.oo.o.oo.oo.', 'Pf': '....o.......o...', 'B': 'o.......o.......'},
    'stomp':  {'B': 'x...x...x...x...', 'Pf': '....x.......x...'},
    'dark':   {'B': 'x..x..x...x.....', 'K': '....x.......x...', 't': 'x.x.xxx.x.x.xxx.'},
    'march':  {'B': 'x.......', 'K': '....x.xo', 't': 'oooo.ooo'},
    'jig':    {'B': 'x.....x.....', 'Pf': '...o.....o..', 't': 'o.oo.oo.oo.o'},
    'waltz':  {'B': 'x...........', 't': '....o...o...'},
    'fill':   {'K': '........xoxoxxxx', 'B': 'x...............'},
}
_kit_cache = {}


def _kit():
    if not _kit_cache:
        for name in KIT:
            p = beat_dir() / f"{name}.wav"
            if p.exists():
                _kit_cache[name] = read_wav(p)[0]
    return _kit_cache


def drum_track(beat, length_beats, bpm, beats_per_bar=4):
    """A mono drum track: beat = [{"from", "to", "pattern"}] (or one dict for the whole song). The grid's steps are
    spread over each bar; 'x' hits full, 'o' soft"""
    spb = 60 / bpm
    out = np.zeros(int((T0 + length_beats * spb + 2) * FS), np.float32)
    kit = _kit()
    if not kit:
        return out
    for seg in (beat if isinstance(beat, list) else [beat]):
        grid = seg['pattern'] if isinstance(seg['pattern'], dict) else GRID.get(seg['pattern'])
        if not grid:
            continue
        start, end = seg.get('from', 0.0), min(seg.get('to', length_beats), length_beats)
        steps = max(len(s) for s in grid.values())
        bar = beats_per_bar if steps in (16, 12) else steps / 4
        b = start
        while b < end - 1e-6:
            for sound, row in grid.items():
                if sound not in kit:
                    continue
                for k, c in enumerate(row):
                    if c not in 'xo':
                        continue
                    at = b + k * bar / len(row)
                    if at >= end - 1e-6:
                        continue
                    i = int((T0 + at * spb - 0.25) * FS)
                    s = kit[sound] * (1.0 if c == 'x' else 0.45)
                    if 0 <= i < len(out):
                        out[i:i + len(s)] += s[:len(out) - i]
            b += bar
    return out


def drum_hits_track(hits, length_beats, bpm):
    """A mono drum track from explicit hits [[beat, sound, gain], ...] (a MIDI file's drum part)"""
    spb = 60 / bpm
    out = np.zeros(int((T0 + length_beats * spb + 2) * FS), np.float32)
    kit = _kit()
    for at, sound, gain in hits:
        if sound not in kit:
            continue
        i = int((T0 + at * spb - 0.25) * FS)
        if 0 <= i < len(out):
            s = kit[sound] * float(gain)
            out[i:i + len(s)] += s[:len(out) - i]
    return out


def piano_track(events, length_beats, bpm):
    """A simple piano-like synth for accompaniment: events [[start beat, beats, midi], ...]"""
    spb = 60 / bpm
    out = np.zeros(int((T0 + length_beats * spb + 3) * FS), np.float32)
    for t, d, m in events:
        f = 440 * 2 ** ((m - 69) / 12)
        dur = d * spb
        n = int((dur + 0.3) * FS)
        tt = np.arange(n) / FS
        env = np.exp(-tt / (0.3 + 0.5 * min(dur, 1.5)))
        att = int(0.004 * FS)
        env[:att] *= np.linspace(0, 1, att)
        end = int(dur * FS)
        env[end:] *= np.exp(-np.arange(n - end) / (0.07 * FS))
        tone = sum(a * np.sin(2 * np.pi * f * h * tt) * np.exp(-tt * h * 1.2)
                   for h, a in ((1, 1.0), (2, 0.45), (3, 0.2), (4, 0.1), (5, 0.05)))
        i = int((T0 + t * spb) * FS)
        if 0 <= i < len(out):
            out[i:i + n] += (tone * env)[:len(out) - i].astype(np.float32)
    return out


# ---------------------------------------------------------------------------------------------------- songs
def phrases(notes, whole=False):
    """[(start beat, notes, index of its first sounding note)]: a part cut at rests of MIN_REST beats or more"""
    out, beat, k, current, start, first = [], 0.0, 0, [], 0.0, 0
    for note in notes:
        midi, beats = note[0], note[1]
        if midi <= 0 and beats >= MIN_REST and not whole:
            if current:
                out.append((start, current, first))
                current = []
        else:
            if not current:
                if midi <= 0:
                    beat += beats
                    continue
                start, first = beat, k
            current.append(list(note))
            if midi > 0:
                k += 1
        beat += beats
    if current:
        out.append((start, current, first))
    return out


def vca(audio, notes, bpm, gate, attack, release, decay=0.0):
    """A synth's amplifier: each note opens at its start and dies away `release` s after its gate closes (a
    creature's long airway would otherwise ring on); with `decay` every note also fades while held (plucked)"""
    env = np.zeros(len(audio), dtype=np.float32)
    spb, t = 60 / bpm, T0
    tail = np.exp(-np.arange(int(6 * release * FS)) / (release * FS)).astype(np.float32)
    for note in notes:
        midi, beats = note[0], note[1]
        g = note[2].get('gate', gate) if len(note) > 2 and isinstance(note[2], dict) else gate
        if midi > 0:
            a, b = int(t * FS), min(len(env), int((t + beats * spb * g) * FS))
            if b > a:
                n = np.arange(b - a)
                shape = np.minimum(1, n / max(1, attack * FS))
                if decay:
                    shape = shape * np.exp(-n / (decay * FS))
                env[a:b] = np.maximum(env[a:b], shape)
                e = min(len(env), b + len(tail))
                env[b:e] = np.maximum(env[b:e], tail[:e - b] * env[b - 1])
        t += beats * spb
    return audio * env


def carve(x, depth_db, centre=2500.0, octaves=1.2):
    """A gentle dip of `depth_db` around `centre` Hz: room for the words"""
    if not depth_db:
        return x
    taps = 1023
    f = np.fft.rfftfreq(taps * 2, 1 / FS)
    bell = np.exp(-0.5 * (np.log2(np.maximum(f, 1.0) / centre) / octaves) ** 2)
    h = np.fft.irfft(10 ** (-depth_db * bell / 20))              # zero-phase, centred on sample 0
    h = np.roll(h, taps - 1)[:taps * 2 - 1] * np.hanning(taps * 2 - 1)   # centred on taps - 1
    y = convolve(x, h)
    return y[taps - 1:taps - 1 + len(x)]


def singing(track, attack=0.03, release=0.3, ahead=0.04):
    """0..1 per sample: how much the voice in `track` is singing, smoothed, starting `ahead` s early"""
    step = 480
    n = len(track) // step
    if n == 0:
        return np.zeros(len(track), np.float32)
    r = np.sqrt((track[:n * step].reshape(n, step) ** 2).mean(axis=1))
    on = (r > r.max() * 0.03).astype(float)
    k = int(ahead * FS / step)
    on = np.concatenate([on[k:], np.zeros(k)])
    g, s = np.zeros(n), 0.0
    for j in range(n):
        s += (on[j] - s) * (1 - np.exp(-step / FS / (attack if on[j] > s else release)))
        g[j] = s
    return np.interp(np.arange(len(track)), np.arange(n) * step + step / 2, g).astype(np.float32)


def song_length(song):
    return max([sum(n[1] for n in p['notes']) for p in song['parts']] or [0.0])


def _render_phrase(job, folder):
    stem = os.path.join(folder, f"p{job['i']}_{job['n']}")
    spec = {'bpm': job['bpm'], 't0': T0, 'notes': job['notes'], **job['spec']}
    with open(stem + '.json', 'w', encoding='utf-8') as f:
        json.dump(spec, f)
    try:
        if job.get('creature'):
            run(['render', 'creature-notes', job['creature'], stem + '.json', stem])
        else:
            run(['render', 'notes', stem + '.json', stem, job['body']])
        audio, _ = read_wav(stem + '.wav')
    finally:
        for ext in ('.json', '.wav'):
            try:
                os.remove(stem + ext)
            except OSError:
                pass
    if job.get('creature'):
        audio = vca(audio, job['notes'], job['bpm'], spec['gate'], *job['envelope'])
    return job['i'], int(round(job['start'] * 60 / job['bpm'] * FS)), audio


def check_song(song):
    """Problems that would stop a render, as text lines (empty = fine)"""
    problems = []
    if not song.get('parts'):
        return ["the song has no parts"]
    if not 20 <= float(song.get('bpm', 0) or 0) <= 400:
        problems.append("bpm must be between 20 and 400")
    for p in song['parts']:
        if not p.get('notes'):
            problems.append(f"{p.get('name', '?')}: no notes")
        elif not p.get('creature') and not p.get('syllables') and not (p.get('lyrics') or '').strip():
            problems.append(f"{p.get('name', '?')}: no lyrics")
    return problems


def render_song(song, out_wav, base_dir=None, workers=None, progress=None, should_stop=None, stems=False):
    """Sing and play a song (see the module notes) into a 48 kHz stereo WAV. progress(done, total, text) is called
    as phrases finish; should_stop() -> True cancels (raises Stopped). Returns a summary dict."""
    problems = check_song(song)
    if problems:
        raise ValueError('; '.join(problems))
    if not available():
        raise RuntimeError("chimera.exe is missing")
    t_all = time.time()
    bpm, vibrato = float(song['bpm']), song.get('vibrato', 20)
    workers = workers or workers_default()
    stop = should_stop or (lambda: False)
    say_progress = progress or (lambda done, total, text: None)

    parts = song['parts']
    say_progress(0, 1, "Reading the lyrics...")
    with cf.ThreadPoolExecutor(workers) as pool:
        syls = list(pool.map(lambda p: [] if p.get('creature') else (p.get('syllables') or syllables(p['lyrics'])),
                             parts))
    syls = [ACCENTS.get(p.get('accent') or 'plain', ACCENTS['plain'])(s) if not p.get('syllables') else s
            for p, s in zip(parts, syls)]
    # the experimental singer's timing, only for a part that asks for it ("perform": true) - see perform()
    syls = [tidy_breaths(p['notes'], perform(s), bpm)
            if s and p.get('perform', False) and p.get('accent') not in ('mumble', 'pyro') else s
            for p, s in zip(parts, syls)]
    first_voice = next((i for i, p in enumerate(parts) if not p.get('creature')), None)
    jobs = []
    for i, (part, syl) in enumerate(zip(parts, syls)):
        sounding = sum(1 for n in part['notes'] if n[0] > 0)
        if not part.get('creature') and len(syl) != sounding:
            raise ValueError(f"{part.get('name', '?')}: {len(syl)} syllables for {sounding} notes - the lyrics and "
                             f"the tune don't match")
        for n, (start, notes, first) in enumerate(phrases(part['notes'])):
            job = dict(i=i, n=n, start=start, notes=notes, bpm=bpm)
            if part.get('creature'):
                job.update(creature=part['creature'],
                           envelope=(part.get('attack', 0.004), part.get('release', 0.03), part.get('decay', 0.0)),
                           spec={'gate': part.get('gate', 0.85), 'level': part.get('level', 1.0),
                                 'params': part.get('params', {}),
                                 **{k: part[k] for k in ('pitch_param', 'glide') if k in part}})
            else:
                count = sum(1 for x in notes if x[0] > 0)
                # the lead (the first sung part) rings unless it says otherwise or is a machine voice
                fx = part.get('fx') or {}
                machine = isinstance(fx, dict) and bool(fx.get('crush') or fx.get('ring'))
                ring = part.get('ring', LEAD_RING if i == first_voice and not machine
                                and part.get('accent') not in ('mumble', 'pyro') else None)
                job.update(body=part.get('body', 'male'),
                           spec={'vibrato': part.get('vibrato', vibrato), 'syllables': syl[first:first + count],
                                 **{k: part[k] for k in ('pressure', 'tension', 'source') if k in part},
                                 **({'ring': float(ring)} if ring else {})})
            jobs.append(job)

    total_beats = song_length(song)
    length = int((T0 + total_beats * 60 / bpm + 3) * FS)
    tracks = np.zeros((len(parts), length), dtype=np.float32)
    folder = work_dir()
    done = 0
    try:
        with cf.ThreadPoolExecutor(workers) as pool:
            pending = {pool.submit(_render_phrase, job, folder) for job in jobs}
            try:
                for fut in cf.as_completed(pending):
                    i, at, audio = fut.result()
                    end = min(length, at + len(audio))
                    tracks[i, at:end] += audio[:end - at]
                    done += 1
                    say_progress(done, len(jobs), f"Singing... {done}/{len(jobs)} phrases")
                    if stop():
                        raise Stopped()
            except BaseException:
                for f in pending:
                    f.cancel()
                raise
    finally:
        shutil.rmtree(folder, ignore_errors=True)

    say_progress(len(jobs), len(jobs), "Mixing...")
    for i, part in enumerate(parts):
        if part.get('fx'):
            fxd = apply_fx(tracks[i], part['fx'], bpm)
            tracks[i] = fxd[:length] if len(fxd) >= length else np.pad(fxd, (0, length - len(fxd)))
    gains = [float(p.get('gain', 1.0)) for p in parts]

    def loudness(i):
        frames = tracks[i][:length // 2400 * 2400].reshape(-1, 2400)
        r = np.sqrt((frames ** 2).mean(axis=1)) * gains[i]
        on = r[r > r.max() * 0.05] if r.max() > 0 else r
        return 20 * np.log10(max(1e-9, float(np.sqrt((on ** 2).mean())) if len(on) else 1e-9))
    if song.get('levels'):
        ref = loudness(0)
        for i, part in enumerate(parts):
            if part['name'] in song['levels'] and i:
                now = loudness(i)
                if now > -150:
                    gains[i] *= 10 ** ((song['levels'][part['name']] - (now - ref)) / 20)
    names = [p['name'] for p in parts]
    focus = song.get('focus')
    lead = names.index(focus['on']) if focus and focus.get('on') in names else 0
    if focus:
        under = focus.get('parts') or [p['name'] for p in parts if p.get('creature')]
        duck = 10 ** (-focus.get('duck', 0) * singing(tracks[lead]) / 20)
        for i, name in enumerate(names):
            if name in under:
                tracks[i] = carve(tracks[i], focus.get('carve', 0)) * duck
    mix = np.zeros((2, length), dtype=np.float32)
    for i, part in enumerate(parts):
        angle = (float(part.get('pan', 0)) + 1) * np.pi / 4
        mix += np.outer([np.cos(angle), np.sin(angle)], tracks[i] * gains[i])
    if stems:
        base = os.path.splitext(out_wav)[0]
        for i, part in enumerate(parts):
            write_wav(f"{base}_{part['name']}.wav", tracks[i] / max(1e-9, float(np.abs(tracks[i]).max())) * 0.9)
    mix = np.stack([reverb(ch, float(song.get('reverb', 0.18))) for ch in mix])
    peak_voices = max(1e-9, float(np.abs(mix).max()))

    def add_under(track, gain):
        nonlocal mix
        if track is None or not len(track) or float(np.abs(track).max()) <= 0:
            return
        track = np.atleast_2d(track)
        if track.shape[0] == 1:
            track = np.vstack([track, track])
        g = gain * peak_voices / max(1e-9, float(np.abs(track).max()))
        if track.shape[1] > mix.shape[1]:
            mix = np.pad(mix, ((0, 0), (0, track.shape[1] - mix.shape[1])))
        mix[:, :track.shape[1]] += track * g
    if song.get('backing') and song['backing'].get('file'):
        path = Path(song['backing']['file'])
        if not path.is_absolute() and base_dir:
            path = Path(base_dir) / path
        if path.exists():
            add_under(read_wav_stereo(path), float(song['backing'].get('gain', 0.5)))
    if song.get('piano'):
        add_under(piano_track(song['piano'], total_beats, bpm), float(song.get('piano_gain', 0.45)))
    if song.get('beat'):
        add_under(drum_track(song['beat'], total_beats, bpm, float(song.get('beats', 4))),
                  float(song.get('beat_gain', 0.5)))
    if song.get('drum_hits'):
        add_under(drum_hits_track(song['drum_hits'], total_beats, bpm), float(song.get('beat_gain', 0.5)))
    last = np.nonzero(np.abs(mix).max(axis=0) > 1e-4)[0]
    mix = mix[:, :last[-1] + FS // 2] if len(last) else mix
    mix *= 0.89 / max(1e-9, float(np.abs(mix).max()))
    write_wav(out_wav, mix)
    seconds = mix.shape[1] / FS
    if song.get('lrc'):
        write_lrc(os.path.splitext(out_wav)[0] + '.lrc', song)
    return {'seconds': seconds, 'took': time.time() - t_all, 'phrases': len(jobs), 'parts': len(parts)}


def write_lrc(path, song):
    """Timed lyrics (.lrc) from the song's "lrc": [[beat, words], ...]"""
    spb = 60 / float(song['bpm'])
    lines = [f"[ti:{song.get('title', '')}]", "[ar:CHIMERA]"]
    for beat, words in song.get('lrc', []):
        t = T0 + float(beat) * spb
        lines.append(f"[{int(t // 60):02d}:{t % 60:05.2f}]{words}")
    with open(path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines) + '\n')
