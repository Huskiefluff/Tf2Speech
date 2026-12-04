"""
Turn sheet music and MIDI files into CHIMERA songs (chimera_engine's song format).

MusicXML (.musicxml / .xml / .mxl - what MuseScore, CPDL and most notation programs export):
  - two voices on one staff (soprano + alto) become separate parts; chord notes become voices of their own;
  - verses stacked under the notes are sung one after the other (a refrain under verse 1 is sung every verse);
    a score with repeat signs is sung through its repeats instead, each voice with its own words;
  - voices without words sing the lead voice's words; a piano / organ / guitar part becomes the accompaniment;
  - each word is checked against CHIMERA's dictionary and fitted to its notes (respelled, split or joined when
    the score's word marks are off); a word that still won't fit is sung as "la"s and reported.
MIDI and karaoke (.mid / .midi / .kar):
  - the melody is the track whose notes line up with the lyrics (or the highest busy track if there are none);
  - karaoke and lyric events are sung; without lyrics, words you type are fitted onto the melody, or the melody is
    played by an instrument;
  - the other tracks become the piano accompaniment and the drum track is played on CHIMERA's beatbox sounds.
"""

import os
import re
import zipfile
import collections
import concurrent.futures as cf
import xml.etree.ElementTree as ET

import chimera_engine as engine
import chimera_tunes as tunes

STEP = {'C': 0, 'D': 2, 'E': 4, 'F': 5, 'G': 7, 'A': 9, 'B': 11}
RESPELL = [(r'iour$', 'ior'), (r'ower(s?)$', r'owr\1'), (r'^(h?)our(s?)$', r'\1owr\2'), (r'ing$', "'n")]
INSTRUMENT = re.compile(r'piano|organ|guitar|accomp|keyboard|harp|pno|kbd|pf\b', re.I)
MAX_FILE = 30 * 1024 * 1024
SUFFIXES = ('.musicxml', '.xml', '.mxl', '.mid', '.midi', '.kar')


class ConvertError(Exception):
    pass


def convert(path, transpose=0, bpm=None, lead_body=None, verses=None, beat=True, piano=True, spell=None,
            lyrics=None, instrument=None, melody_track=None, title=None):
    """Any supported file -> (song, report lines)"""
    ext = os.path.splitext(path)[1].lower()
    if os.path.getsize(path) > MAX_FILE:
        raise ConvertError("that file is too big (over 30 MB)")
    if ext in ('.mid', '.midi', '.kar'):
        return convert_midi(path, transpose=transpose, bpm=bpm, lead_body=lead_body, beat=beat, piano=piano,
                            lyrics=lyrics, instrument=instrument, melody_track=melody_track, title=title)
    if ext in ('.musicxml', '.xml', '.mxl'):
        return convert_musicxml(path, transpose=transpose, bpm=bpm, lead_body=lead_body, verses=verses, beat=beat,
                                piano=piano, spell=spell, title=title)
    raise ConvertError("use a MusicXML (.musicxml, .xml, .mxl) or MIDI (.mid, .midi, .kar) file")


# ===================================================================================================== MusicXML
def load_xml(path):
    if zipfile.is_zipfile(path):
        z = zipfile.ZipFile(path)
        try:
            container = z.read('META-INF/container.xml').decode('utf-8', 'replace')
            inner = re.search(r'full-path="([^"]+)"', container).group(1)
        except (KeyError, AttributeError):
            inner = next((n for n in z.namelist() if n.lower().endswith(('.xml', '.musicxml'))
                          and not n.startswith('META-INF')), None)
            if not inner:
                raise ConvertError("that .mxl has no score inside")
        if z.getinfo(inner).file_size > 80 * 1024 * 1024:
            raise ConvertError("the score inside the .mxl is too big")
        raw = z.read(inner)
    else:
        raw = open(path, 'rb').read()
    if b'<!ENTITY' in raw:
        raise ConvertError("the score declares XML entities - not reading it")
    try:
        root = ET.fromstring(raw)
    except ET.ParseError as e:
        raise ConvertError(f"not a readable MusicXML file ({e})")
    if root.tag == 'score-timewise':
        raise ConvertError("timewise MusicXML isn't supported - export it as partwise (the usual kind)")
    return root


def play_order(part):
    """[(measure index, pass)]: measures in sung order, repeats and 1st/2nd endings written out"""
    measures = part.findall('measure')
    order, i, start, pas, jumped, ending = [], 0, 0, 1, False, None
    guard = 0
    while i < len(measures) and guard < 20000:
        guard += 1
        m = measures[i]
        repeats = list(m.iter('repeat'))
        endings = list(m.iter('ending'))
        if any(r.get('direction') == 'forward' for r in repeats) and not jumped:
            start, pas = i, 1
        jumped = False
        begins = next((e for e in endings if e.get('type') == 'start'), None)
        if begins is not None:
            ending = [int(n) for n in re.findall(r'\d+', begins.get('number', ''))]
        play = not ending or pas in ending
        if any(e.get('type') in ('stop', 'discontinue') for e in endings):
            ending = None
        if not play:
            i += 1
            continue
        order.append((i, pas))
        back = next((r for r in repeats if r.get('direction') == 'backward'), None)
        if back is not None and pas < int(back.get('times') or 2):
            pas, i, jumped, ending = pas + 1, start, True, None
            continue
        if back is not None:
            start, pas = i + 1, 1
        i += 1
    return order


def verse_number(label):
    digits = re.findall(r'\d+', label or '1')
    return int(digits[-1]) if digits else 1


def lyric_of(note):
    out = {}
    for ly in note.findall('lyric'):
        text = ' '.join((t.text or '').strip() for t in ly.findall('text'))
        if text.strip():
            out[verse_number(ly.get('number'))] = (ly.findtext('syllabic') or 'single', text.strip())
    return out


def midi_of(pitch):
    return 12 * (int(pitch.findtext('octave')) + 1) + STEP[pitch.findtext('step')] + round(
        float(pitch.findtext('alter') or 0))


def every_note(part, order=None):
    """All pitched notes of a part, chord notes included: (start beat, beats, midi, staff.voice, in a chord)"""
    out = []
    measures = part.findall('measure')
    divisions, measure_start = 1, 0.0
    for i, _ in (order if order is not None else [(i, 1) for i in range(len(measures))]):
        pos, longest, last_start = 0.0, 0.0, 0.0
        for el in measures[i]:
            if el.tag == 'attributes' and el.findtext('divisions'):
                divisions = int(el.findtext('divisions'))
            elif el.tag in ('backup', 'forward'):
                d = int(el.findtext('duration')) / divisions
                pos += d if el.tag == 'forward' else -d
            elif el.tag == 'note':
                if el.find('grace') is not None or el.find('cue') is not None:
                    continue
                d = int(el.findtext('duration') or 0) / divisions
                chord = el.find('chord') is not None
                start = last_start if chord else pos
                pitch = el.find('pitch')
                if pitch is not None and 'stop' not in {t.get('type') for t in el.findall('tie')}:
                    out.append((measure_start + start, d, midi_of(pitch), (el.findtext('staff') or '1') + '.' + (
                        el.findtext('voice') or '1'), chord))
                elif pitch is not None and out:
                    for k in range(len(out) - 1, -1, -1):
                        if out[k][2] == midi_of(pitch) and abs(out[k][0] + out[k][1] - (measure_start + start)) < 1e-6:
                            out[k] = (out[k][0], out[k][1] + d) + out[k][2:]
                            break
                if not chord:
                    last_start = pos
                    pos += d
            longest = max(longest, pos)
        measure_start += longest
    return out


def voices_of(part, order=None):
    events = collections.defaultdict(list)
    measures = part.findall('measure')
    divisions, measure_start = 1, 0.0
    for i, pas in (order if order is not None else [(i, 1) for i in range(len(measures))]):
        pos, longest, last_start, in_chord = 0.0, 0.0, 0.0, 1
        for el in measures[i]:
            if el.tag == 'attributes' and el.findtext('divisions'):
                divisions = int(el.findtext('divisions'))
            elif el.tag in ('backup', 'forward'):
                d = int(el.findtext('duration')) / divisions
                pos += d if el.tag == 'forward' else -d
            elif el.tag == 'note':
                if el.find('grace') is not None or el.find('cue') is not None:
                    continue
                d = int(el.findtext('duration') or 0) / divisions
                voice = (el.findtext('staff') or '1') + '.' + (el.findtext('voice') or '1')
                chord = el.find('chord') is not None
                in_chord = in_chord + 1 if chord else 1
                key, start = (f"{voice}#{in_chord}", last_start) if chord else (voice, pos)
                pitch = el.find('pitch')
                midi = 0 if pitch is None else midi_of(pitch)
                ties = {t.get('type') for t in el.findall('tie')}
                events[key].append(dict(t=measure_start + start, d=d, midi=midi, lyr=lyric_of(el), tie=ties, pas=pas))
                if not chord:
                    last_start = pos
                    pos += d
            longest = max(longest, pos)
        measure_start += longest
    return events, measure_start


def tidy(events, total):
    out, t = [], 0.0
    for e in sorted(events, key=lambda e: e['t']):
        if e['t'] > t + 1e-6:
            out.append(dict(t=t, d=e['t'] - t, midi=0, lyr={}, tie=set()))
        prev = out[-1] if out else None
        if prev and prev['midi'] and prev['midi'] == e['midi'] and 'start' in prev['tie'] and 'stop' in e['tie']:
            prev['d'] += e['d']
            prev['tie'] = e['tie']
        elif prev and not prev['midi'] and not e['midi']:
            prev['d'] += e['d']
        else:
            out.append(dict(e))
        t = e['t'] + e['d']
    if total > t + 1e-6:
        out.append(dict(t=t, d=total - t, midi=0, lyr={}, tie=set()))
    return out


def verse_timeline(at, verse):
    out = []
    for t in sorted(at):
        lyr = at[t]
        if verse in lyr:
            out.append((t, lyr[verse]))
        elif set(lyr) == {1}:
            out.append((t, lyr[1]))
    return out


def sing_along(voice, syls):
    """A voice's notes with one syllable (or None = hold) each, following the lead's syllables"""
    onsets = [(t, s) for t, s in syls if s is not None]
    notes, k = [], 0
    for e in voice:
        if not e['midi']:
            notes.append([0, e['d'], None])
            continue
        start, end = e['t'], e['t'] + e['d']
        while k < len(onsets) and onsets[k][0] < start - 1e-6:
            k += 1
        inside = []
        while k < len(onsets) and onsets[k][0] < end - 1e-6:
            inside.append(onsets[k])
            k += 1
        if not inside:
            notes.append([e['midi'], e['d'], None])
            continue
        cut = [start] + [t for t, _ in inside[1:]] + [end]
        if inside[0][0] > start + 1e-6:
            cut = [start, inside[0][0]] + [t for t, _ in inside[1:]] + [end]
            notes.append([e['midi'], cut[1] - cut[0], None])
            cut = cut[1:]
        for (t, syl), a, b in zip(inside, cut, cut[1:]):
            notes.append([e['midi'], b - a, syl])
    return notes


def count_syllables(words):
    def one(w):
        try:
            return w, len(engine.syllables(w))
        except Exception:
            return w, 0
    with cf.ThreadPoolExecutor(engine.workers_default()) as pool:
        return dict(pool.map(one, sorted(set(words))))


def lyrics_for(notes, spell):
    """Words from per-note (syllabic, text) marks: [{pieces, holds, word}]"""
    words, open_word, after_rest = [], None, True
    for midi, beats, syl in notes:
        if not midi:
            after_rest = True
            continue
        if syl is None and (not words or after_rest):
            syl = ('single', 'ah')
        after_rest = False
        if syl is None:
            (open_word or words[-1])['holds'][-1] += 1
            continue
        syllabic, text = syl
        if open_word is None or syllabic in ('single', 'begin'):
            open_word = dict(pieces=[], holds=[])
            words.append(open_word)
        open_word['pieces'].append(text)
        open_word['holds'].append(0)
        if syllabic in ('single', 'end'):
            open_word = None
    for w in words:
        w['word'] = letters(''.join(w['pieces']), spell)
    return words


def letters(text, spell):
    joined = re.sub(r"[^A-Za-z']", '', text.replace('’', "'")).strip("'")
    return spell.get(joined.lower(), joined) or 'ah'


def respellings(word):
    return [word] + [re.sub(a, b, word, flags=re.I) for a, b in RESPELL if re.search(a, word, flags=re.I)]


def fit_score_words(ws, spell, cache):
    """Make every word fit its notes (respell, split wrongly joined words, join a wrongly split start). A word that
    still won't fit is sung as "la"s. Returns (words, problems)."""
    def fits(word, k):
        return next((c for c in respellings(word) if 0 < cache.get(c, 0) <= k), None)

    wanted = set()
    for i, w in enumerate(ws):
        wanted.update(respellings(w['word']))
        for p in w['pieces']:
            wanted.update(respellings(letters(p, spell)))
            for x in p.split():
                wanted.update(respellings(letters(x, spell)))
        if i:
            wanted.update(respellings(letters(''.join(ws[i - 1]['pieces'] + w['pieces']), spell)))
    missing = [c for c in wanted if c not in cache]
    if missing:
        cache.update(count_syllables(missing))
    room = lambda w: len(w['pieces']) + sum(w['holds'])
    out, problems = [], []
    for w in ws:
        k = len(w['pieces'])
        word = fits(w['word'], room(w))
        if word:
            out.append(dict(w, word=word))
            continue
        pieces = [fits(letters(p, spell), 1 + h) for p, h in zip(w['pieces'], w['holds'])]
        if k > 1 and all(pieces):
            out += [dict(pieces=[p], holds=[h], word=p) for p, h in zip(pieces, w['holds'])]
            continue
        if out:
            prev = out[-1]
            joined = fits(letters(''.join(prev['pieces'] + w['pieces']), spell), room(prev) + room(w))
            if joined:
                out[-1] = dict(pieces=prev['pieces'] + w['pieces'], holds=prev['holds'] + w['holds'], word=joined)
                continue
        if k == 1 and len(w['pieces'][0].split()) > 1:
            own = [x for x in reversed(w['pieces'][0].split()) if fits(letters(x, spell), room(w))]
            if own:
                out.append(dict(w, word=fits(letters(own[0], spell), room(w))))
                continue
        problems.append(f"{w['word'].lower()} ({cache.get(w['word'], 0)} syllables on {room(w)} notes)")
        out.append(dict(w, word=None))
    return out, problems


def tokens_for(words, cache):
    """the lyrics string: each word, '-' for every extra note it holds; an unfitting word becomes "la"s"""
    tokens = []
    for w in words:
        n_notes = len(w['pieces']) + sum(w['holds'])
        if w['word'] is None:
            tokens += ['la'] * n_notes
            continue
        tokens += [w['word']] + ['-'] * (n_notes - cache[w['word']])
    return ' '.join(tokens)


def voice_names(order, part_names, voices):
    if not any(part_names.get(v.split('/')[0]) for v in order):
        names = (['soprano', 'alto', 'tenor', 'bass'] if len(order) == 4
                 else [f'voice{i + 1}' for i in range(len(order))])
        return names, [None] * len(order)
    names, bodies, seen = [], [], collections.Counter()
    by_part = collections.defaultdict(list)
    for v in order:
        by_part[v.split('/')[0]].append(v)
    used = set()
    for v in order:
        pid = v.split('/')[0]
        base = re.sub(r'[^a-z0-9]+', '', part_names.get(pid, '').lower()) or pid.lower()
        main = max(by_part[pid], key=lambda w: sum(1 for e in voices[w] if e['midi']))
        if v != main:
            seen[base] += 1
        name = base if v == main else f"{base}{seen[base] + 1}"
        while name in used:
            name += 'x'
        used.add(name)
        names.append(name)
        bodies.append('female' if re.search(r'sop|alt|mezzo|treble|cant', base) else
                      'male' if re.search(r'ten|bas|bar', base) else None)
    return names, bodies


def time_signature(score):
    t = next(score.iter('time'), None)
    try:
        return (int(t.findtext('beats')), int(t.findtext('beat-type'))) if t is not None else (4, 4)
    except (TypeError, ValueError):
        return 4, 4


def first_measure(score):
    part = score.find('part')
    m = part.find('measure')
    divisions, pos, longest = 1, 0.0, 0.0
    for el in m:
        if el.tag == 'attributes' and el.findtext('divisions'):
            divisions = int(el.findtext('divisions'))
        elif el.tag in ('backup', 'forward'):
            d = int(el.findtext('duration')) / divisions
            pos += d if el.tag == 'forward' else -d
        elif el.tag == 'note' and el.find('chord') is None and el.find('grace') is None:
            pos += int(el.findtext('duration') or 0) / divisions
        longest = max(longest, pos)
    return longest


def beat_pattern(beats, beat_type):
    """A drum-machine pattern for a time signature, and the bar length in quarter-note beats"""
    bar = beats * 4 / beat_type
    if beat_type == 8 and beats % 3 == 0:
        return 'jig', bar
    if beats == 3:
        return 'waltz', bar
    if beats == 2:
        return 'march', bar
    return 'rock', bar


def convert_musicxml(path, transpose=0, bpm=None, lead_body=None, verses=None, beat=True, piano=True, spell=None,
                     title=None):
    spell = {k.lower(): v for k, v in (spell or {}).items()}
    score = load_xml(path)
    tempos = [float(s.get('tempo')) for s in score.iter('sound') if s.get('tempo')]
    bpm = float(bpm or (tempos[0] if tempos else 100))
    first = score.find('part')
    if first is None:
        raise ConvertError("the score has no parts")
    has_repeats = next(first.iter('repeat'), None) is not None
    order_m = play_order(first) if has_repeats else None
    voices = {}
    for part in score.findall('part'):
        events, total = voices_of(part, order_m)
        for v, ev in events.items():
            if any(e['midi'] for e in ev):
                voices[f"{part.get('id')}/{v}"] = tidy(ev, total)
    if not voices:
        raise ConvertError("no notes in the score")
    leads = [v for v, ev in voices.items() if any(e['lyr'] for e in ev)]
    if not leads:
        raise ConvertError("the score has no words - use a MIDI file or the Sing tab to sing your own words")
    part_names = {sp.get('id'): sp.findtext('part-name') or '' for sp in score.iter('score-part')}
    instrument = lambda v: bool(INSTRUMENT.search(part_names.get(v.split('/')[0], '')))
    singing = [v for v, ev in voices.items() if any(e['lyr'] for e in ev) or not instrument(v)]
    accompaniment = {v for v in voices if v not in singing}
    voices_all, voices = voices, {v: voices[v] for v in singing}
    lead = max(leads, key=lambda v: sum(1 for e in voices[v] if e['lyr']))
    lead_staff = lead.rsplit('.', 1)[0]
    at = collections.defaultdict(dict)
    for v, ev in voices_all.items():
        if v.rsplit('.', 1)[0] == lead_staff:
            for e in ev:
                for n, syl in e['lyr'].items():
                    at[round(e['t'], 6)].setdefault(n, syl)
    verse_numbers = sorted({n for lyr in at.values() for n in lyr})
    verses = [v for v in (verses or verse_numbers) if v in verse_numbers] or verse_numbers
    avg = {v: sum(e['midi'] for e in ev if e['midi']) / max(1, sum(1 for e in ev if e['midi']))
           for v, ev in voices.items()}
    order = sorted(voices, key=lambda v: -avg[v])
    if len(order) > 12:
        order = order[:12]

    def word_source(v):
        if any(e['lyr'] for e in voices_all[v]):
            return v
        base = v.split('#')[0]
        if base in voices_all and any(e['lyr'] for e in voices_all[base]):
            return base
        same = [w for w in voices_all if w.split('/')[0] == v.split('/')[0] and any(e['lyr'] for e in voices_all[w])]
        return max(same, key=lambda w: sum(1 for e in voices_all[w] if e['lyr'])) if same else lead

    def own_timeline(src):
        lines = sorted({n for e in voices_all[src] for n in e['lyr']})
        out = []
        for e in voices_all[src]:
            if not e['midi'] or not e['lyr']:
                continue
            line = lines[e['pas'] - 1] if e['pas'] - 1 < len(lines) else None
            syl = (e['lyr'].get(line) if line is not None else None) or e['lyr'].get(lines[0])
            if syl:
                out.append((e['t'], syl))
        return out

    beats_n, beat_type = time_signature(score)
    pattern, bar = beat_pattern(beats_n, beat_type)
    use_piano = piano and bool(accompaniment)
    backing = beat or use_piano
    gap = bar if backing else 1.0
    length = max(sum(e['d'] for e in ev) for ev in voices_all.values())
    rounds = [1] if has_repeats else verses
    sung = {}
    for v in order:
        notes = []
        if has_repeats:
            notes = sing_along(voices[v], own_timeline(word_source(v))) + [[0, gap, None]]
        else:
            for n in verses:
                notes += sing_along(voices[v], verse_timeline(at, n)) + [[0, gap, None]]
        sung[v] = [[m + transpose if m else 0, b, s] for m, b, s in notes]
    cache, problems = {}, collections.Counter()
    words = {}
    for v, n in sung.items():
        words[v], bad = fit_score_words(lyrics_for(n, spell), spell, cache)
        problems.update(bad)
    names, bodies = voice_names(order, part_names, voices)
    parts = []
    for i, v in enumerate(order):
        notes = [[m, round(b, 4)] for m, b, _ in sung[v]]
        merged = []
        for m, b in notes:
            if merged and m <= 0 and merged[-1][0] <= 0:
                merged[-1][1] += b
            else:
                merged.append([m, b])
        body = (lead_body if i == 0 and lead_body else bodies[i] or
                ('female' if avg[v] + transpose >= 60 else 'male'))
        main = '#' not in v and sum(1 for m, b in merged if m > 0) >= 0.5 * max(
            sum(1 for e in voices[w] if e['midi']) for w in order if w.split('/')[0] == v.split('/')[0])
        pan = -0.5 + (i / (len(order) - 1) if len(order) > 1 else 0.5)
        parts.append(dict(name=names[i], body=body, gain=(1.0 if i == 0 else 0.85) if main else 0.65,
                          pan=round(pan, 2), notes=merged, lyrics=tokens_for(words[v], cache), accent='clear'))
    song = dict(title=title or os.path.splitext(os.path.basename(path))[0], bpm=bpm, beats=bar, vibrato=22,
                reverb=0.22 if not backing else 0.15, parts=parts)
    total = len(rounds) * (length + gap)
    if use_piano:
        events = []
        sung_keys = set(singing)
        for part in score.findall('part'):
            for t, d, m, key, chord in every_note(part, order_m):
                if chord or f"{part.get('id')}/{key}" not in sung_keys:
                    events.append((t, d, m + transpose))
        song['piano'] = [[round(i * (length + gap) + t, 4), round(d, 4), m]
                         for i in range(len(rounds)) for t, d, m in events][:6000]
        song['piano_gain'] = 0.5
    if beat:
        pickup = first_measure(score) % bar
        song['beat'] = [{'from': pickup, 'to': total - gap, 'pattern': pattern}]
        song['beat_gain'] = 0.45
    report = [f"{len(parts)} voices, verses {verses}, {bpm:g} bpm, {beats_n}/{beat_type}"
              + (", repeats written out" if has_repeats else "")
              + (", piano accompaniment" if use_piano else "") + (", beat" if beat else "")]
    if problems:
        report.append("Sung as 'la' (respell these and convert again): " + ', '.join(sorted(problems)))
    return song, report


# ===================================================================================================== MIDI
def _read_varlen(data, i):
    value = 0
    for _ in range(4):
        b = data[i]
        i += 1
        value = (value << 7) | (b & 0x7F)
        if not b & 0x80:
            break
    return value, i


def read_midi(path):
    """{'ppq', 'tempo' (us per quarter), 'time_sig', 'tracks': [{'name', 'notes': [(start, end, pitch, vel, ch)],
    'lyrics': [(tick, text)], 'text': [(tick, text)]}]}"""
    data = open(path, 'rb').read()
    if data[:4] != b'MThd':
        raise ConvertError("not a MIDI file")
    hlen = int.from_bytes(data[4:8], 'big')
    ntracks = int.from_bytes(data[10:12], 'big')
    division = int.from_bytes(data[12:14], 'big')
    if division & 0x8000:
        raise ConvertError("SMPTE-timed MIDI files aren't supported")
    i = 8 + hlen
    out = {'ppq': division, 'tempo': None, 'time_sig': (4, 4), 'tracks': []}
    for _ in range(ntracks):
        if data[i:i + 4] != b'MTrk':
            break
        tlen = int.from_bytes(data[i + 4:i + 8], 'big')
        tr = data[i + 8:i + 8 + tlen]
        i += 8 + tlen
        track = {'name': '', 'notes': [], 'lyrics': [], 'text': []}
        on = {}
        tick, j, status = 0, 0, 0
        while j < len(tr):
            delta, j = _read_varlen(tr, j)
            tick += delta
            if j >= len(tr):
                break
            b = tr[j]
            if b == 0xFF:
                kind = tr[j + 1]
                ln, j = _read_varlen(tr, j + 2)
                payload = tr[j:j + ln]
                j += ln
                if kind == 0x51 and out['tempo'] is None and ln == 3:
                    out['tempo'] = int.from_bytes(payload, 'big')
                elif kind == 0x58 and ln >= 2 and out['time_sig'] == (4, 4):
                    out['time_sig'] = (payload[0], 2 ** payload[1])
                elif kind == 0x03 and not track['name']:
                    track['name'] = payload.decode('latin-1', 'replace').strip()
                elif kind == 0x05:
                    track['lyrics'].append((tick, _text(payload)))
                elif kind == 0x01:
                    track['text'].append((tick, _text(payload)))
                elif kind == 0x2F:
                    break
                continue
            if b in (0xF0, 0xF7):
                ln, j = _read_varlen(tr, j + 1)
                j += ln
                continue
            if b & 0x80:
                status = b
                j += 1
            elif not status:
                break
            kind, ch = status & 0xF0, status & 0x0F
            if kind in (0x80, 0x90, 0xA0, 0xB0, 0xE0):
                if j + 1 >= len(tr):
                    break
                a, v = tr[j], tr[j + 1]
                j += 2
                if kind == 0x90 and v > 0:
                    on.setdefault((ch, a), []).append((tick, v))
                elif kind == 0x80 or (kind == 0x90 and v == 0):
                    started = on.get((ch, a))
                    if started:
                        t0, vel = started.pop(0)
                        if tick > t0:
                            track['notes'].append((t0, tick, a, vel, ch))
            else:                                   # program change, channel pressure: one data byte
                j += 1
        out['tracks'].append(track)
    return out


def _text(payload):
    for enc in ('utf-8', 'cp1252', 'latin-1'):
        try:
            return payload.decode(enc)
        except UnicodeDecodeError:
            continue
    return payload.decode('latin-1', 'replace')


def midi_lyrics(mid):
    """[(tick, text)] from lyric events, or karaoke (.kar) text events (without its @ headers)"""
    best = []
    for tr in mid['tracks']:
        if len(tr['lyrics']) > len(best):
            best = tr['lyrics']
    if len(best) < 4:
        for tr in mid['tracks']:
            kar = [(t, x) for t, x in tr['text'] if not x.startswith('@')]
            if len(kar) > len(best) and len(kar) >= 4:
                best = kar
    return [(t, x) for t, x in best if x.strip(' \r\n\\/')]


def melody_candidates(mid):
    """[(index, label, notes)] for the tracks/channels a melody could be on (not the drums)"""
    out = []
    for k, tr in enumerate(mid['tracks']):
        by_ch = collections.defaultdict(list)
        for n in tr['notes']:
            if n[4] != 9:
                by_ch[n[4]].append(n)
        for ch, notes in sorted(by_ch.items()):
            if len(notes) >= 8:
                avg = sum(n[2] for n in notes) / len(notes)
                label = f"track {k + 1}{' ' + tr['name'] if tr['name'] else ''} (channel {ch + 1}, {len(notes)} notes, " \
                        f"around {engine.note_name(avg)})"
                out.append(((k, ch), label, notes))
    return out


def skyline(notes):
    """one note at a time: at each start the highest note; a note is cut where the next starts"""
    starts = collections.defaultdict(list)
    for n in notes:
        starts[n[0]].append(n)
    line = [max(group, key=lambda n: n[2]) for t, group in sorted(starts.items())]
    out = []
    for i, n in enumerate(line):
        end = n[1]
        if i + 1 < len(line):
            end = min(end, line[i + 1][0])
        if end > n[0]:
            out.append((n[0], end, n[2]))
    return out


def lyric_marks(lyrics, onsets, ppq):
    """Attach lyric pieces to the melody's notes: {note index: (syllabic, text)}. A piece starting with a space, /
    or \\ starts a new word; one ending in '-' (or followed by a piece with no space) continues the word."""
    marks, k = {}, 0
    tol = ppq / 6
    raw = [(t, x) for t, x in lyrics if x.strip(' /\\\r\n-')]
    # two conventions: karaoke joins a word's syllables with nothing and starts words with a space or /;
    # lyric events often end a syllable that continues with '-' ("Twin-" "kle")
    hyphen_style = sum(1 for _, x in raw if x.rstrip(' \r\n').endswith('-')) >= max(2, len(raw) // 20)
    pieces = []
    for idx, (t, x) in enumerate(raw):
        prev = raw[idx - 1][1] if idx else None
        if prev is None or x[:1] in (' ', '/', '\\', '\r', '\n') or prev[-1:] in (' ', '\r', '\n'):
            new = True
        else:
            new = not prev.rstrip(' \r\n').endswith('-') if hyphen_style else False
        pieces.append([t, x.strip(' /\\\r\n').rstrip('-').strip(), new, False])
    for p in range(len(pieces)):          # a piece ends a word when the next one starts a word
        pieces[p][3] = p + 1 >= len(pieces) or pieces[p + 1][2]
    for t, text, starts, ends in pieces:
        while k < len(onsets) and onsets[k] < t - tol:
            k += 1
        if k >= len(onsets) or abs(onsets[k] - t) > tol * 3:
            continue
        syllabic = 'single' if starts and ends else 'begin' if starts else 'end' if ends else 'middle'
        if k not in marks:
            marks[k] = (syllabic, text)
        k += 1
    return marks


def midi_summary(path):
    """For the Convert tab: (melody choices [(index, label)], has lyrics, bpm, time signature)"""
    mid = read_midi(path)
    cands = melody_candidates(mid)
    bpm = 60_000_000 / (mid['tempo'] or 500_000)
    return [(c[0], c[1]) for c in cands], bool(midi_lyrics(mid)), round(bpm, 1), mid['time_sig']


def convert_midi(path, transpose=0, bpm=None, lead_body=None, beat=True, piano=True, lyrics=None, instrument=None,
                 melody_track=None, title=None):
    mid = read_midi(path)
    ppq = mid['ppq']
    tempo_bpm = 60_000_000 / (mid['tempo'] or 500_000)
    bpm = float(bpm or round(tempo_bpm, 2))
    cands = melody_candidates(mid)
    if not cands:
        raise ConvertError("no melody found in that MIDI file")
    words = midi_lyrics(mid)
    if melody_track is not None:
        chosen = next((c for c in cands if tuple(c[0]) == tuple(melody_track)), None)
        if chosen is None:
            raise ConvertError("that track isn't in the file")
    elif words:
        def match(c):
            starts = sorted({n[0] for n in c[2]})
            hits, k = 0, 0
            for t, _ in words:
                while k < len(starts) and starts[k] < t - ppq / 6:
                    k += 1
                if k < len(starts) and abs(starts[k] - t) <= ppq / 6:
                    hits += 1
            return hits
        chosen = max(cands, key=match)
    else:
        chosen = max(cands, key=lambda c: (sum(n[2] for n in c[2]) / len(c[2])) + min(len(c[2]), 200) / 20)
    line = skyline(chosen[2])
    first_tick = min(n[0] for tr in mid['tracks'] for n in tr['notes'])    # where the music starts (intro included)
    bar_ticks = ppq * mid['time_sig'][0] * 4 / mid['time_sig'][1]
    origin = int(first_tick // bar_ticks * bar_ticks)               # ...rounded down to its bar
    notes, t = [], origin
    for s, e, p in line:
        if s - t > ppq / 16:
            notes.append([0, round((s - t) / ppq, 4)])
        elif notes and s > t:
            notes[-1][1] = round(notes[-1][1] + (s - t) / ppq, 4)
        notes.append([p + transpose, round((e - s) / ppq, 4)])
        t = e
    total = (t - origin) / ppq
    beats_n, beat_type = mid['time_sig']
    pattern, bar = beat_pattern(beats_n, beat_type)
    report = [f"melody: {chosen[1]}", f"{bpm:g} bpm, {beats_n}/{beat_type}"]
    title = title or os.path.splitext(os.path.basename(path))[0]
    avg = sum(n[0] for n in notes if n[0] > 0) / max(1, sum(1 for n in notes if n[0] > 0))
    body = lead_body or ('female' if avg >= 60 else 'male')
    lead = None
    if instrument:
        inst = engine.INSTRUMENTS[instrument]
        lead = engine.instrument_part('lead', inst, notes, bpm)
        report.append(f"played by: {instrument}")
    elif lyrics and lyrics.strip():
        phrases, cur = [], []
        for n in notes:
            cur.append(n)
            if n[0] <= 0 and n[1] >= 1.0:
                phrases.append(cur)
                cur = []
        if cur:
            phrases.append(cur)
        syls = engine.syllables(engine.speech_text(lyrics))
        if not syls:
            raise ConvertError("there are no words to sing")
        fitted, sung, lines, used = tunes.fit_words(syls, phrases, max_rounds=1)
        lead = {'name': 'lead', 'body': body, 'gain': 1.0, 'pan': 0.0, 'notes': fitted,
                'syllables': engine.ACCENTS['clear'](sung)}
        report.append(f"your words: {used} of {len(syls)} syllables fit the melody")
    elif words:
        onsets = [n_start for n_start, _, _ in line]
        marks = lyric_marks(words, onsets, ppq)
        per_note, k = [], 0
        for n in notes:
            if n[0] > 0:
                per_note.append([n[0], n[1], marks.get(k)])
                k += 1
            else:
                per_note.append([0, n[1], None])
        cache = {}
        fitted, problems = fit_score_words(lyrics_for(per_note, {}), {}, cache)
        lead = {'name': 'lead', 'body': body, 'gain': 1.0, 'pan': 0.0, 'notes': [[m, b] for m, b in notes],
                'lyrics': tokens_for(fitted, cache), 'accent': 'clear'}
        report.append(f"words from the file: {len(marks)} syllables on {len(onsets)} notes")
        if problems:
            report.append("Sung as 'la': " + ', '.join(sorted(set(problems))))
    else:
        raise ConvertError("this MIDI file has no words: type some words to sing, or pick an instrument to play "
                           "the melody")
    song = {'title': title, 'bpm': round(bpm, 2), 'beats': bar, 'vibrato': 18, 'reverb': 0.15, 'parts': [lead]}
    melody_key = chosen[0]
    if piano:
        events = []
        for k, tr in enumerate(mid['tracks']):
            for s, e, p, vel, ch in tr['notes']:
                if ch == 9 or ((k, ch) == tuple(melody_key)) or s < origin:
                    continue
                events.append([round((s - origin) / ppq, 4), round((e - s) / ppq, 4), p + transpose])
        events.sort()
        if events:
            song['piano'] = events[:8000]
            song['piano_gain'] = 0.45
            report.append(f"accompaniment: {len(events)} notes on the piano")
    if beat:
        hits = []
        for tr in mid['tracks']:
            for s, e, p, vel, ch in tr['notes']:
                if ch != 9 or s < origin:
                    continue
                sound = GM_DRUMS.get(p)
                if sound:
                    hits.append([round((s - origin) / ppq, 4), sound[0], round(sound[1] * vel / 127, 3)])
        if hits:
            song['drum_hits'] = hits[:12000]
            report.append(f"drums: {len(hits)} hits on CHIMERA's beatbox")
        else:
            song['beat'] = [{'from': 0, 'to': total, 'pattern': pattern}]
            report.append("beat: a drum machine (the file has no drum track)")
        song['beat_gain'] = 0.45
    if song.get('piano') or song.get('beat') or song.get('drum_hits'):
        song['focus'] = {'on': 'lead', 'duck': 4, 'carve': 3, 'parts': []}
    return song, report


# General MIDI drums -> CHIMERA beatbox sounds (sound, gain); cymbals use the open hat, not the crash's hiss
GM_DRUMS = {35: ('B', 1.0), 36: ('B', 1.0), 37: ('K', 0.5), 38: ('K', 0.9), 40: ('K', 0.9), 39: ('Pf', 0.8),
            42: ('t', 0.5), 44: ('t', 0.4), 46: ('tss', 0.5), 41: ('B', 0.6), 43: ('B', 0.6), 45: ('B', 0.55),
            47: ('B', 0.55), 48: ('B', 0.5), 50: ('B', 0.5), 49: ('tss', 0.6), 57: ('tss', 0.6), 51: ('t', 0.4),
            59: ('t', 0.4), 53: ('t', 0.45), 54: ('t', 0.35), 70: ('t', 0.3), 82: ('t', 0.3)}
