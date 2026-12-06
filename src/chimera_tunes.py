"""
Tunes for CHIMERA to sing, and fitting any words onto them.

Built-in tunes are traditional / public-domain melodies (and Chimera's own Daisy Bell from its MIT demo songs).
Any words can be sung to any tune: the words are split into syllables by CHIMERA's dictionary and laid onto the
tune a phrase at a time (a word is not split across phrases unless it is longer than one; a comma, a full stop or a
new line is where a phrase can end; notes left over hold the last vowel to the phrase's end; when there are more
words, the tune repeats - see fit_words). "Freestyle" makes a new melody that fits the words
exactly. Chords come from the tune, or are worked out from the melody (key finding + the best chord per bar) so a
band can play along with any melody.
"""

import re
import zlib
import random

import chimera_engine as engine

# Tunes are written in the female / child register; a male voice sings them an octave lower.
# phrases: one "NOTE:beats ..." string per phrase; chords: one "CHORD:beats ..." per phrase (or None: worked out)
TUNES = {
    'Twinkle Twinkle': dict(
        bpm=100, beats=4,
        phrases=["C4:1 C4:1 G4:1 G4:1 A4:1 A4:1 G4:2", "F4:1 F4:1 E4:1 E4:1 D4:1 D4:1 C4:2",
                 "G4:1 G4:1 F4:1 F4:1 E4:1 E4:1 D4:2", "G4:1 G4:1 F4:1 F4:1 E4:1 E4:1 D4:2",
                 "C4:1 C4:1 G4:1 G4:1 A4:1 A4:1 G4:2", "F4:1 F4:1 E4:1 E4:1 D4:1 D4:1 C4:2"],
        chords=["C:4 F:2 C:2", "F:2 C:2 G:2 C:2", "C:2 F:2 C:2 G:2", "C:2 F:2 C:2 G:2", "C:4 F:2 C:2",
                "F:2 C:2 G:2 C:2"],
        words="Twinkle, twinkle, little star, how I wonder what you are. Up above the world so high, like a "
              "diamond in the sky. Twinkle, twinkle, little star, how I wonder what you are."),
    'Frere Jacques': dict(
        bpm=112, beats=4,
        phrases=["C4:1 D4:1 E4:1 C4:1 C4:1 D4:1 E4:1 C4:1", "E4:1 F4:1 G4:2 E4:1 F4:1 G4:2",
                 "G4:.5 A4:.5 G4:.5 F4:.5 E4:1 C4:1 G4:.5 A4:.5 G4:.5 F4:.5 E4:1 C4:1",
                 "C4:1 G3:1 C4:2 C4:1 G3:1 C4:2"],
        chords=["C:8", "C:8", "C:8", "C:1 G:1 C:2 C:1 G:1 C:2"],
        words="Are you sleeping, are you sleeping, Brother John, Brother John? Morning bells are ringing, morning "
              "bells are ringing, ding, dang, dong, ding, dang, dong."),
    'Row Your Boat': dict(
        bpm=66, beats=2,
        phrases=["C4:1 C4:1 C4:.667 D4:.333 E4:1", "E4:.667 D4:.333 E4:.667 F4:.333 G4:2",
                 "C5:.333 C5:.333 C5:.333 G4:.333 G4:.333 G4:.333 E4:.333 E4:.333 E4:.333 C4:.333 C4:.333 C4:.333",
                 "G4:.667 F4:.333 E4:.667 D4:.333 C4:2"],
        chords=["C:4", "C:2 G:2", "C:4", "G:2 C:2"],
        words="Row, row, row your boat, gently down the stream. Merrily, merrily, merrily, merrily, life is but "
              "a dream."),
    'Ode to Joy': dict(
        bpm=112, beats=4,
        phrases=["E4:1 E4:1 F4:1 G4:1 G4:1 F4:1 E4:1 D4:1 C4:1 C4:1 D4:1 E4:1 E4:1.5 D4:.5 D4:2",
                 "E4:1 E4:1 F4:1 G4:1 G4:1 F4:1 E4:1 D4:1 C4:1 C4:1 D4:1 E4:1 D4:1.5 C4:.5 C4:2",
                 "D4:1 D4:1 E4:1 C4:1 D4:1 E4:.5 F4:.5 E4:1 C4:1 D4:1 E4:.5 F4:.5 E4:1 D4:1 C4:1 D4:1 G3:2",
                 "E4:1 E4:1 F4:1 G4:1 G4:1 F4:1 E4:1 D4:1 C4:1 C4:1 D4:1 E4:1 D4:1.5 C4:.5 C4:2"],
        chords=["C:4 G:4 C:4 C:2 G:2", "C:4 G:4 C:4 G:2 C:2", "G:4 G:2 C:2 G:4 C:2 G:2", "C:4 G:4 C:4 G:2 C:2"],
        words="Raise your voices, sing together, all the friends we ever had. Through the good times and "
              "the hard ones, we were never really sad."),
    'Jingle Bells': dict(
        bpm=120, beats=4,
        phrases=["E4:1 E4:1 E4:2 E4:1 E4:1 E4:2 E4:1 G4:1 C4:1.5 D4:.5 E4:4",
                 "F4:1 F4:1 F4:1.5 F4:.5 F4:1 E4:1 E4:1 E4:.5 E4:.5 E4:1 D4:1 D4:1 E4:1 D4:2 G4:2",
                 "E4:1 E4:1 E4:2 E4:1 E4:1 E4:2 E4:1 G4:1 C4:1.5 D4:.5 E4:4",
                 "F4:1 F4:1 F4:1 F4:1 F4:1 E4:1 E4:1 E4:.5 E4:.5 G4:1 G4:1 F4:1 D4:1 C4:4"],
        chords=["C:16", "F:4 C:4 D7:4 G:4", "C:16", "F:4 C:4 G:4 C:4"],
        words="Jingle bells, jingle bells, jingle all the way. Oh what fun it is to ride in a one horse open "
              "sleigh, hey! Jingle bells, jingle bells, jingle all the way. Oh what fun it is to ride in a one horse "
              "open sleigh."),
    'Happy Birthday': dict(
        bpm=100, beats=3,
        phrases=["C4:.75 C4:.25 D4:1 C4:1 F4:1 E4:2", "C4:.75 C4:.25 D4:1 C4:1 G4:1 F4:2",
                 "C4:.75 C4:.25 C5:1 A4:1 F4:1 E4:1 D4:1", "Bb4:.75 Bb4:.25 A4:1 F4:1 G4:1 F4:2"],
        chords=["F:4 C:2", "C:4 F:2", "F:4 Bb:2", "Bb:1 F:2 C:1 F:2"],
        words="Happy birthday to you, happy birthday to you, happy birthday dear Scout, happy birthday to you."),
    'Daisy Bell': dict(       # Harry Dacre, 1892 - as in CHIMERA's demo songs
        bpm=175, beats=3,
        phrases=["F#4:3 D#4:3 B3:3 F#3:3", "G#3:1 A#3:1 B3:1 G#3:2 B3:1 F#3:6",
                 "C#4:3 F#4:3 D#4:3 B3:3", "G#3:1 A#3:1 B3:1 C#4:2 D#4:1 C#4:5",
                 "D#4:1 E4:1 D#4:1 C#4:1 F#4:2 D#4:1 C#4:1 B3:4", "C#4:1 D#4:2 B3:1 G#3:2 B3:1 G#3:1 F#3:4",
                 "F#3:1 B3:2 D#4:1 C#4:2 F#3:1 B3:2 D#4:1 C#4:1 D#4:1 E4:1 F#4:1 D#4:1 B3:1 C#4:2 F#3:1 B3:6"],
        chords=None,
        words="Daisy, Daisy, give me your answer do. I'm half crazy, all for the love of you. It won't be a "
              "stylish marriage, I can't afford a carriage, but you'll look sweet upon the seat of a bicycle built "
              "for two."),
    'Drunken Sailor': dict(
        bpm=176, beats=4,
        phrases=["A4:1 A4:.5 A4:.5 A4:1 A4:.5 A4:.5 A4:1 D4:1 F4:1 A4:1",
                 "G4:1 G4:.5 G4:.5 G4:1 G4:.5 G4:.5 G4:1 C4:1 E4:1 G4:1",
                 "A4:1 A4:.5 A4:.5 A4:1 A4:.5 A4:.5 A4:1 B4:1 C5:1 D5:1",
                 "C5:1 A4:1 G4:1 E4:1 D4:2 D4:2 r:2",
                 # the chorus has its own rhythm ("Way, hay and up she rises"): on the verse's notes "rises" came
                 # three notes early and its last vowel was held up the D-F-A
                 "A4:2 A4:1.5 A4:.5 A4:1 D4:1 F4:1 A4:1", "G4:2 G4:1.5 G4:.5 G4:1 C4:1 E4:1 G4:1",
                 "A4:2 A4:1.5 A4:.5 A4:1 B4:1 C5:1 D5:1", "C5:1 A4:1 G4:1 E4:1 D4:2 D4:2 r:2"],
        chords=["Dm:8", "C:8", "Dm:8", "C:2 Am:2 Dm:6", "Dm:8", "C:8", "Dm:8", "C:2 Am:2 Dm:6"],
        words="What shall we do with a drunken sailor, what shall we do with a drunken sailor, what shall we do "
              "with a drunken sailor, early in the morning? Way hay and up she rises, way hay and up she rises, way "
              "hay and up she rises, early in the morning."),
    'Korobeiniki': dict(      # the Russian folk tune (A section only)
        bpm=144, beats=4,
        phrases=["E5:1 B4:.5 C5:.5 D5:1 C5:.5 B4:.5 A4:1 A4:.5 C5:.5 E5:1 D5:.5 C5:.5 B4:1.5 C5:.5 D5:1 E5:1 "
                 "C5:1 A4:1 A4:1.5 r:.5",
                 "D5:1.5 F5:.5 A5:1 G5:.5 F5:.5 E5:1.5 C5:.5 E5:1 D5:.5 C5:.5 B4:1 B4:.5 C5:.5 D5:1 E5:1 C5:1 "
                 "A4:1 A4:1.5 r:.5"],
        chords=None, words="", register_shift=-12),
    'Shave and a Haircut': dict(
        bpm=120, beats=4,
        phrases=["C4:1 G3:.5 G3:.5 A3:1 G3:1 r:1 B3:1 C4:1 r:1"],     # 8 beats, like its chords (it was 7: on a
                                                                     # repeat the band came in a beat late)
        chords=["C:4 G:2 C:2"], words="Shave and a haircut, two bits!"),
    'Freestyle': dict(bpm=112, beats=4, phrases=[], chords=None, words="",
                      freestyle=True),
}
TUNE_NAMES = list(TUNES)

# Singers: body, octave (vs the written tune), and settings for the sung part
SINGERS = {
    'Male': dict(body='male', octave=-12),
    'Female': dict(body='female', octave=0),
    'Kid': dict(body='child', octave=0),
    'Foreman': dict(body='male:scale=1.22,pharynx=1.14,fold=1.4,open=-0.06', octave=-12, pressure=10.0,
                    tension=0.38, accent='southern'),
    'Big Man': dict(body='male:scale=1.15,pharynx=1.08,fold=1.25,open=-0.03', octave=-12, pressure=10.0,
                    tension=0.6, accent='strongman'),
    'Giant': dict(body='male:scale=1.3,pharynx=1.18,fold=1.5', octave=-24),
    'Robot': dict(body='male', octave=-12, vibrato=0, fx='Robot'),
    'Chipmunk': dict(body='child:scale=0.85', octave=12),
    'Mumble': dict(body='male', octave=-12, accent='mumble'),
}

KS_MAJOR = [6.35, 2.23, 3.48, 2.33, 4.38, 4.09, 2.52, 5.19, 2.39, 3.66, 2.29, 2.88]
KS_MINOR = [6.33, 2.68, 3.52, 5.38, 2.60, 3.53, 2.54, 4.75, 3.98, 2.69, 3.34, 3.17]
NAMES = ['C', 'C#', 'D', 'Eb', 'E', 'F', 'F#', 'G', 'Ab', 'A', 'Bb', 'B']


def find_key(notes):
    """(tonic pitch class, 'major' | 'minor') of a melody (Krumhansl-Schmuckler)"""
    weight = [0.0] * 12
    for n in notes:
        if n[0] > 0:
            weight[int(round(n[0])) % 12] += n[1]
    if not any(weight):
        return 0, 'major'
    best = None
    for tonic in range(12):
        for mode, prof in (('major', KS_MAJOR), ('minor', KS_MINOR)):
            rot = [prof[(pc - tonic) % 12] for pc in range(12)]
            mx, my = sum(weight) / 12, sum(rot) / 12
            num = sum((a - mx) * (b - my) for a, b in zip(weight, rot))
            den = (sum((a - mx) ** 2 for a in weight) * sum((b - my) ** 2 for b in rot)) ** 0.5
            score = num / den if den else 0
            if best is None or score > best[0]:
                best = (score, tonic, mode)
    return best[1], best[2]


def auto_chords(notes, beats_per_bar=4, key=None):
    """A chord per bar for a melody: the diatonic chord holding most of the bar's notes (the home chord first
    and last). Returns [(chord name, beats), ...] covering the melody"""
    tonic, mode = key or find_key(notes)
    if mode == 'major':
        degrees = [(0, ''), (5, ''), (7, ''), (9, 'm'), (2, 'm'), (7, '7')]
    else:
        degrees = [(0, 'm'), (5, 'm'), (7, ''), (8, ''), (10, ''), (3, '')]
    cands = [NAMES[(tonic + d) % 12] + q for d, q in degrees]
    total = sum(n[1] for n in notes)
    bars = max(1, int(-(-total // beats_per_bar)))
    weights = [[0.0] * 12 for _ in range(bars)]
    firsts = [None] * bars
    t = 0.0
    for n in notes:
        if n[0] > 0:
            b = min(bars - 1, int(t // beats_per_bar))
            weights[b][int(round(n[0])) % 12] += n[1] * (1.5 if abs(t - b * beats_per_bar) < 1e-6 else 1.0)
            if firsts[b] is None:
                firsts[b] = int(round(n[0])) % 12
        t += n[1]
    out, prev = [], None
    for b in range(bars):
        if not any(weights[b]):
            name = prev or cands[0]
        else:
            def score(c, k):
                pcs = engine.chord(c)[0]
                s = sum(weights[b][pc] for pc in pcs) - 0.35 * sum(weights[b][pc] for pc in range(12) if pc not in pcs)
                s += 0.3 if k == 0 else (0.15 if k in (1, 2) else 0)          # prefer the home chord, IV and V
                s += 0.2 if b in (0, bars - 1) and k == 0 else 0
                s += 0.1 if c == prev else 0
                return s
            name = max(((c, k) for k, c in enumerate(cands)), key=lambda ck: score(*ck))[0]
        beats = min(beats_per_bar, total - b * beats_per_bar)
        if out and out[-1][0] == name:
            out[-1] = (name, out[-1][1] + beats)
        else:
            out.append((name, beats))
        prev = name
    return out


def parse_chords(text):
    out = []
    for tok in (text or '').split():
        name, _, beats = tok.partition(':')
        out.append((None if name in ('N', 'r') else name, float(beats or 4)))
    return out


def tune_phrases(name):
    """[(notes, chords)] per phrase of a built-in tune"""
    t = TUNES[name]
    shift = t.get('register_shift', 0)
    notes = [[[n[0] + shift if n[0] > 0 else 0, n[1]] for n in engine.parse_tune(p)] for p in t['phrases']]
    if t.get('chords'):
        chords = [[(c, b) for c, b in parse_chords(s)] for s in t['chords']]
    else:
        flat = [n for ph in notes for n in ph]
        allc = auto_chords(flat, t['beats'])
        chords = _cut_chords(allc, [sum(n[1] for n in ph) for ph in notes])
    return list(zip(notes, chords))


def _cut_chords(chords, lengths):
    """split one chord timeline into pieces of the given lengths"""
    out, queue = [], [list(c) for c in chords]
    for length in lengths:
        piece, need = [], length
        while need > 1e-6 and queue:
            name, beats = queue[0]
            take = min(beats, need)
            piece.append((name, take))
            need -= take
            queue[0][1] -= take
            if queue[0][1] <= 1e-6:
                queue.pop(0)
        if need > 1e-6:
            piece.append((piece[-1][0] if piece else 'C', need))
        out.append(piece)
    return out


def line_ends(text):
    """Words typed line by line: the end of a line is a place where a phrase of the tune can end, like a comma"""
    lines = [ln.strip() for ln in (text or '').splitlines() if ln.strip()]
    return ' '.join(ln if ln[-1] in ',.;:!?' or i == len(lines) - 1 else ln + ',' for i, ln in enumerate(lines))


def _held(s):
    """a held note of a stretched word ("knoooow" -> know ~ ~), as engine.sung_syllables() writes it"""
    return bool(s.get('melisma')) and s.get('text') == '~'


def words_of(syls):
    """[(first syllable index, last + 1)] for each word. The held notes of a stretched word stay with it, so they
    are never sent ahead to open the next phrase"""
    out, start = [], 0
    for i, s in enumerate(syls):
        last = i == len(syls) - 1
        if last or (s.get('wordEnd') and not _held(syls[i + 1])):
            out.append((start, i + 1))
            start = i + 1
    return out


def fit_words(syls, phrase_notes, max_rounds=4):
    """Lay syllables onto phrases (cycling through the tune up to max_rounds times). Returns (notes, syllables, lines,
    used) where lines = [(start beat, text)] per sung phrase and used = how many syllables were sung.

    A phrase takes whole words until the next one does not fit; notes left over hold its last vowel. It ends early,
    at a comma or full stop, only when it is at least 60% full AND the words up to the next comma would not fit in
    the notes that are left.

    Until 2026-12-04 it ended there without looking ahead, and that put the tunes' own words on the wrong notes
    ("the melody goes off by a word or two"): Jingle Bells' "hey!" opened the next phrase and every word after it
    came a note late, Row Your Boat's fourth "merrily" was sung on "life is but a dream", Frere Jacques and Shave
    and a Haircut started the tune again for their last words. Two more things skipped words: a word longer than a
    whole phrase lost its last syllables (now it runs on into the next phrase), and a phrase of rests only swallowed
    a word."""
    words = words_of(syls)
    ends = [bool(syls[b - 1].get('phraseEnd')) for _, b in words]      # a comma or full stop after this word

    def to_next_stop(k):
        """syllables from word k up to the next comma or full stop"""
        n = 0
        for j in range(k, len(words)):
            n += words[j][1] - words[j][0]
            if ends[j]:
                break
        return n

    notes_out, syl_out, lines = [], [], []
    beat, w, used = 0.0, 0, 0
    rounds = 0
    while w < len(words) and rounds < max_rounds:
        for ph in phrase_notes:
            if w >= len(words):
                break
            slots = sum(1 for n in ph if n[0] > 0)
            chosen, k = [], w
            while k < len(words) and slots:
                a, b = words[k]
                if len(chosen) + (b - a) > slots:
                    break
                chosen += list(range(a, b))
                k += 1
                if (ends[k - 1] and k < len(words) and len(chosen) >= slots * 0.6
                        and len(chosen) + to_next_stop(k) > slots):
                    break                       # a comma near the phrase's end, and what follows would be cut in two
            if not chosen and slots:             # one word longer than the whole phrase: it runs on into the next one
                a, b = words[w]
                chosen = list(range(a, a + slots))
                words[w] = (a + slots, b)
            seq = [syls[i] for i in chosen]
            while seq and len(seq) < slots:
                seq.append(engine.hold_syllable(seq[-1]))
            text, word = [], ''
            for i in chosen:                     # whole words for the timed lyrics ("Twin" + "kle" -> "Twinkle")
                piece = syls[i].get('text', '')
                if piece not in ('~', '-'):
                    word += piece
                if syls[i].get('wordEnd') and word:
                    text.append(word)
                    word = ''
            if word:
                text.append(word)
            if text:
                lines.append((beat, ' '.join(text)))
            ph = [list(n) for n in ph]
            if ph[-1][0] > 0 and ph[-1][1] >= 1.0:   # a breath at the phrase's end (and a place to cut the render)
                ph[-1][1] -= 0.5
                ph.append([0, 0.5])
            notes_out += ph
            syl_out += seq
            beat += sum(n[1] for n in ph)
            used += len(chosen)
            w = k
        rounds += 1
    return notes_out, syl_out, lines, used


def freestyle(syls, beats_per_bar=4, key_pc=0, seed=None):
    """A new melody fitting the words exactly: a phrase per line (cut at punctuation, or every ~10 syllables),
    stressed syllables on longer notes, a walk on the major pentatonic that comes home at each line's end"""
    rng = random.Random(seed)
    scale = [0, 2, 4, 7, 9]
    ladder = [60 + key_pc + 12 * o + s for o in (-1, 0, 1) for s in scale]
    home = ladder.index(60 + key_pc)
    lines, current = [], []
    for s in syls:
        current.append(s)
        if (s.get('phraseEnd') and len(current) >= 4) or len(current) >= 11 and s.get('wordEnd'):
            lines.append(current)
            current = []
    if current:
        lines.append(current)
    phrases = []
    for n, line in enumerate(lines):
        idx = home + rng.choice([0, 1, 2])
        notes = []
        for i, s in enumerate(line):
            last = i == len(line) - 1
            stressed = s['nucleus'].get('stress') == 1 and s.get('wordEnd') is not None
            beats = 2.0 if last else (1.0 if stressed and rng.random() < 0.55 else 0.5)
            if last:
                idx = home if n % 2 == 1 or n == len(lines) - 1 else home + 2
            else:
                idx = max(1, min(len(ladder) - 2, idx + rng.choice([-2, -1, -1, 0, 1, 1, 2])))
            notes.append([ladder[idx], beats])
        used = sum(x[1] for x in notes)
        pad = (-used) % beats_per_bar or 0
        if pad < 1:
            pad += beats_per_bar
        notes.append([0, pad])
        phrases.append(notes)
    return phrases


def harmony_line(notes, chords):
    """A second voice: under each melody note, the highest chord tone at least a third below it"""
    timeline, t = [], 0.0
    for name, beats in chords:
        timeline.append((t, t + beats, name))
        t += beats
    out, t = [], 0.0
    for n in notes:
        if n[0] <= 0:
            out.append([0, n[1]])
        else:
            name = next((c for a, b, c in timeline if a - 1e-6 <= t < b - 1e-6 and c), None)
            m = int(round(n[0]))
            if name:
                pcs = engine.chord(name)[0]
                h = next((x for x in range(m - 3, m - 10, -1) if x % 12 in pcs), m - 4)
            else:
                h = m - 4
            out.append([h, n[1]])
        t += n[1]
    return out


# Harmony voices, as on the albums ('High', 'High + low', 'Full'; 'Low' alone is harmony_line above, the voice the
# app always had). Each one sings the lead's words on a line of its own: "high" and "low" move in
# thirds with the tune inside the song's key and settle on a chord tone wherever a note is held or starts a bar;
# the bass sings the chords' roots. (gain, pan) per voice: kept well under the lead, which must stay clear.
BARBERSHOP = 'Barbershop quartet'
HARMONIES = {'Off': [], 'Low': ['low'], 'High': ['high'], 'High + low': ['high', 'low'],
             'Full (high, low, bass)': ['high', 'low', 'bass'], BARBERSHOP: ['tenor', 'bari', 'bass']}
HARMONY_NAMES = list(HARMONIES)
HARMONY_MIX = {'high': (0.4, 0.3), 'low': (0.4, -0.3), 'bass': (0.5, 0.0), 'tenor': (0.36, 0.3), 'bari': (0.4, -0.3)}
BARBERSHOP_VIBRATO = 4           # a quartet sings straight tones, so the chords lock
BARBERSHOP_TAG = 2.0             # beats the last chord is held beyond the tune
MAJOR_STEPS, MINOR_STEPS = (0, 2, 4, 5, 7, 9, 11), (0, 2, 3, 5, 7, 8, 10)


def harmony_name(value):
    """A harmony setting as one of HARMONY_NAMES. Settings saved before there was a choice hold True or False
    (the "Harmony voice" tick box, which was one low voice)."""
    if isinstance(value, str) and value in HARMONIES:
        return value
    return 'Low' if value is True else 'Off'


def _third(p, up, scale):
    """Two steps of the song's scale from p (a note outside the key moves 3 or 4 semitones)"""
    pc = p % 12
    if pc not in scale:
        for d in ((3, 4) if up else (-3, -4)):
            if (pc + d) % 12 in scale:
                return p + d
        return p + (4 if up else -3)
    d = (scale[(scale.index(pc) + (2 if up else -2)) % 7] - pc) % 12
    return p + d if up else p + d - 12


def harmony_voices(notes, chords, roles, beats_per_bar=4):
    """Harmony lines for a lead: {role: [[midi, beats], ...]} with the lead's own rhythm and rests.
    notes = the lead as sung; chords = [(name or None, beats), ...] under it.

    Where the voices sit depends on the lead. Over a low (male) tune "high" is a third above and "low" a third
    below. A high tune has no room above it (the voices turn breathy up there), so both go under it: a third
    and a sixth below. Under a very low tune (the Giant) both go above. A harmony note that is held for a beat
    or more, or starts a bar, moves to the nearest chord tone - never the lead's own note. The bass sings each
    chord's root in the octave from C2, under every lead but the Giant."""
    sounding = sorted(int(round(n[0])) for n in notes if n[0] > 0)
    out = {r: [] for r in roles}
    if not sounding:
        return {r: [[0, n[1]] for n in notes] for r in roles}
    middle = sounding[len(sounding) // 2]
    tonic, mode = find_key(notes)
    scale = sorted((tonic + d) % 12 for d in (MINOR_STEPS if mode == 'minor' else MAJOR_STEPS))
    if middle < 46:                                   # role: (a third above or below, then moved by)
        where = {'high': (True, 12), 'low': (True, 0)}
    elif middle < 62:
        where = {'high': (True, 0), 'low': (False, 0)}
    else:
        where = {'high': (False, 0), 'low': (True, -12)}
    timeline, t = [], 0.0
    for name, beats in chords:
        timeline.append((t, t + beats, name))
        t += beats
    tones, t = [], 0.0                                 # the chord under each sounding note
    for n in notes:
        beats = n[1]
        if n[0] <= 0:
            for r in out:
                out[r].append([0, beats])
            t += beats
            continue
        p = int(round(n[0]))
        name = next((c for a, b, c in timeline if a - 1e-6 <= t < b - 1e-6 and c), None)
        pcs, root = engine.chord(name) if name else (None, p % 12)
        strong = beats >= 1 or abs(t - round(t / beats_per_bar) * beats_per_bar) < 1e-6
        picked = {}
        for r in out:
            if r == 'bass':
                picked[r] = 36 + (root - 36) % 12     # C2..B2: under every lead but the Giant
                continue
            up, moved = where[r]
            q = _third(p, up, scale)
            if strong and pcs and q % 12 not in pcs:
                lo, hi = (p + 2, p + 9) if q > p else (p - 9, p - 2)
                near = [c for c in range(lo, hi + 1) if c % 12 in pcs and c % 12 != p % 12]
                if near:
                    q = min(near, key=lambda c: (abs(c - q), c))
            picked[r] = q + moved
        for r, q in picked.items():
            out[r].append([q, beats])
        tones.append((pcs, p % 12))
        t += beats
    for r, line in out.items():                       # a whole line that leaves the singable range moves an octave
        pitches = [x[0] for x in line if x[0] > 0]
        shift = 12 if min(pitches) < 36 else (-12 if max(pitches) > 77 else 0)
        if shift:
            out[r] = [[x[0] + shift if x[0] > 0 else 0, x[1]] for x in line]
    if 'high' in out and 'low' in out:
        # After those moves the two can have swapped places or met on one note: the upper one is "high", and
        # where they meet "low" takes the next chord tone down (or sings an octave under)
        k = 0
        for hi, lo in zip(out['high'], out['low']):
            if hi[0] <= 0:
                continue
            pcs, lead_pc = tones[k]
            k += 1
            hi[0], lo[0] = max(hi[0], lo[0]), min(hi[0], lo[0])
            if hi[0] == lo[0]:
                under = [c for c in range(hi[0] - 9, hi[0] - 1) if c >= 36 and pcs and c % 12 in pcs
                         and c % 12 != lead_pc]
                if under:
                    lo[0] = max(under)
                elif hi[0] - 12 >= 36:
                    lo[0] = hi[0] - 12
                else:
                    hi[0] += 12
    return out


# The added voices sing the lead's words, with their own top end taken off. Every voice singing every s, t and k
# stacked them into a hiss on each word (measured: +4.3 dB above 4 kHz with three voices; it was heard at
# once), so the hiss band is filtered out of the harmony voices and the lead alone has it.
# Tried and dropped: letting them sing only the vowels. That removed the hiss too, but a speech recogniser then
# heard 72-73% of the words wrong instead of 57-60% - vowels held through the gaps where the lead's consonants
# sit cover them up, while voices that close and open with the lead do not.
HARMONY_TONE = {'lowpass': 3500}


def barbershop_voices(notes, chords):
    """Tenor, baritone and bass around a lead, the barbershop way: {role: [[midi, beats], ...]}.
    Every note is a full chord, close together, all four moving in the lead's rhythm:
    - the bass sings the chord's root (C2..B2);
    - the tenor sits just above the lead on a chord tone, the baritone just below it (or between lead and tenor
      when the lead is too low to leave room), and between them they fill in what the chord still lacks - the
      third first, then the seventh, then the fifth - so a seventh chord sounds complete in four voices;
    - a plain major chord on the key's fifth degree is sung as a seventh chord (the "barbershop seventh");
    - each voice takes the nearest note that does the job, so the lines are singable; every note is a chord tone.
    The three always sit in a men's quartet register; a lead far above or below it (Female, Kid, the Giant) is
    harmonised as if it sang in that register."""
    out = {'tenor': [], 'bari': [], 'bass': []}
    sounding = sorted(int(round(n[0])) for n in notes if n[0] > 0)
    if not sounding:
        return {r: [[0, n[1]] for n in notes] for r in out}
    middle, fold = sounding[len(sounding) // 2], 0
    while middle + fold < 46:
        fold += 12
    while middle + fold > 61:
        fold -= 12
    tonic, mode = find_key(notes)
    scale = sorted((tonic + d) % 12 for d in (MINOR_STEPS if mode == 'minor' else MAJOR_STEPS))
    timeline, t = [], 0.0
    for name, beats in chords:
        timeline.append((t, t + beats, name))
        t += beats
    last = {'tenor': None, 'bari': None}
    t = 0.0
    for n in notes:
        beats = n[1]
        if n[0] <= 0:
            for r in out:
                out[r].append([0, beats])
            t += beats
            continue
        p = int(round(n[0])) + fold
        lead_pc = p % 12
        name = next((c for a, b, c in timeline if a - 1e-6 <= t < b - 1e-6 and c), None)
        if name:
            pcs, root = engine.chord(name)
            steps = {(pc - root) % 12 for pc in pcs}
            if steps == {0, 4, 7} and (root - tonic) % 12 == 7:
                steps.add(10)                                       # the barbershop seventh
            tone = lambda *choices: next(((root + c) % 12 for c in choices if c in steps), None)
            wanted = [x for x in (tone(4, 3), tone(10, 11, 9), tone(7, 6, 8, 5, 2), root) if x is not None]
            pcs = {(root + c) % 12 for c in steps}
            bass = 36 + (root - 36) % 12

            def pick(role, low, high, missing, aim, lead_too=False):
                near = [q for q in range(low, high + 1) if q % 12 in pcs and q != p and (lead_too or q % 12 != lead_pc)]
                if not near:
                    return None
                rank = lambda q: missing.index(q % 12) if q % 12 in missing else len(missing)
                home = last[role] if last[role] is not None else aim
                return min(near, key=lambda q: (rank(q), abs(q - home), q))
            missing = [x for x in wanted if x != lead_pc and x != root] + [root]
            tenor = pick('tenor', p + 2, p + 9, missing, p + 4)
            if tenor is None:
                tenor = pick('tenor', p + 2, p + 12, missing, p + 4, lead_too=True)
            missing = [x for x in missing if x != tenor % 12] or [root]
            # the baritone: under the lead if there is room above the bass, else between lead and tenor, else
            # above the tenor (the two then swap names: the tenor is the top voice)
            bari = (pick('bari', max(bass + 2, p - 9), p - 2, missing, p - 4)
                    or pick('bari', p + 2, tenor - 2, missing, p + 3)
                    or pick('bari', tenor + 2, tenor + 7, missing, tenor + 3)
                    or pick('bari', bass + 1, tenor + 9, missing, p - 4, lead_too=True))
            if bari > tenor:
                tenor, bari = bari, tenor
        else:                                                      # no chord known here: thirds around the lead
            tenor, bari, bass = _third(p, True, scale), _third(p, False, scale), 36 + (p - 36) % 12
        last['tenor'], last['bari'] = tenor, bari
        for r, q in (('tenor', tenor), ('bari', bari), ('bass', bass)):
            out[r].append([q, beats])
        t += beats
    return out


def harmony_parts(notes, chords, harmony, sung, vibrato=14, beats_per_bar=4, high_lead=False):
    """The harmony voices as song parts (chimera_engine format).
    'Low' alone is the one voice the "Harmony voice" tick box always added (harmony_line), left exactly as it
    was. In the other choices each voice gets the body its line suits: female from about G#3 up, male below."""
    choice = harmony_name(harmony)
    if choice == 'Low':
        return [{'name': 'harmony', 'body': 'female' if high_lead else 'male', 'gain': 0.4, 'pan': 0.3,
                 'notes': harmony_line(notes, chords), 'syllables': [dict(x) for x in sung], 'vibrato': vibrato}]
    parts = []
    roles = HARMONIES[choice]
    quartet = choice == BARBERSHOP                    # men's voices, also for a tenor line that sits fairly high
    lines = barbershop_voices(notes, chords) if quartet else harmony_voices(notes, chords, roles, beats_per_bar)
    for role, line in lines.items():
        pitches = sorted(x[0] for x in line if x[0] > 0)
        if not pitches:
            continue
        gain, pan = HARMONY_MIX[role]
        parts.append({'name': role, 'body': 'female' if pitches[len(pitches) // 2] >= (62 if quartet else 56) else 'male',
                      'gain': gain, 'pan': pan, 'notes': line, 'syllables': [dict(x) for x in sung],
                      'vibrato': vibrato, **({'fx': dict(HARMONY_TONE)} if HARMONY_TONE else {})})
    return parts


def make_song(lyrics, tune='Freestyle', singer='Male', band='A cappella', key_shift=0, tempo=1.0, accent='clear',
              harmony=False, title=None, custom_tune=None, intro_bars=None):
    """A ready-to-render song (chimera_engine format) singing `lyrics` to a tune. custom_tune: "NOTE:beats ..." with
    | between phrases, used when tune == 'Custom'. harmony: one of HARMONY_NAMES (True = 'Low', as the old tick
    box). Returns (song, report)"""
    syls = engine.sung_syllables(line_ends(lyrics))         # numbers and chat words as words, like the TTS;
                                                            # a stretched word ("knoooow") is held over more notes
    if not syls:
        raise ValueError("there are no words to sing")
    s = SINGERS.get(singer, SINGERS['Male'])
    if tune == 'Custom':
        if not (custom_tune or '').strip():
            raise ValueError("type a tune first (like C4:1 D4:1 E4:2 | E4:1 D4:1 C4:2)")
        phrases = [engine.parse_tune(p) for p in custom_tune.split('|') if p.strip()]
        beats_per_bar, bpm = 4, 110
        flat = [n for p in phrases for n in p]
        chords = _cut_chords(auto_chords(flat, beats_per_bar), [sum(n[1] for n in p) for p in phrases])
    elif TUNES.get(tune, {}).get('freestyle'):
        seed = zlib.crc32(lyrics.encode('utf-8'))
        phrases = freestyle(syls, 4, 0, seed)
        beats_per_bar, bpm = 4, TUNES[tune]['bpm']
        flat = [n for p in phrases for n in p]
        chords = _cut_chords(auto_chords(flat, beats_per_bar, (0, 'major')), [sum(n[1] for n in p) for p in phrases])
    else:
        t = TUNES[tune]
        pc = tune_phrases(tune)
        phrases, chords = [p for p, _ in pc], [c for _, c in pc]
        beats_per_bar, bpm = t['beats'], t['bpm']
    notes, sung, lines, used = fit_words(syls, phrases)
    if not sung:
        raise ValueError("the tune has no notes to sing, only rests")
    # the chord timeline follows the phrases actually sung (the tune may have repeated)
    plan, ci, t_sung = [], 0, 0.0
    total = sum(n[1] for n in notes)
    while t_sung < total - 1e-6:
        plan += list(chords[ci % len(chords)])
        t_sung += sum(b for _, b in chords[ci % len(chords)])
        ci += 1
    octave = s['octave'] + int(key_shift)
    notes = [[n[0] + octave if n[0] > 0 else 0, n[1]] for n in notes]
    plan = [(engine.transpose_chord(c, octave % 12) if c else None, b) for c, b in plan]
    sung = engine.ACCENTS.get(s.get('accent') or accent, engine.ACCENTS['clear'])(sung)
    bpm *= tempo
    intro = intro_bars if intro_bars is not None else (1 if band != 'A cappella' else 0)
    lead_in = intro * beats_per_bar
    if lead_in:
        notes = [[0, lead_in]] + notes
        plan = [(plan[0][0], lead_in)] + plan
    quartet = harmony_name(harmony) == BARBERSHOP
    vibrato = min(s.get('vibrato', 14), BARBERSHOP_VIBRATO) if quartet else s.get('vibrato', 14)
    if quartet:
        # A lead that goes under A2 leaves no room between it and the bass (Daisy Bell an octave down reaches
        # F#2): for this style the whole song - tune and chords - moves up by what is missing, 5 semitones at most
        low = min((n[0] for n in notes if n[0] > 0), default=45)
        lift = int(min(5, max(0, 45 - low))) if s['octave'] < 0 and low >= 40 else 0
        if lift:
            notes = [[n[0] + lift if n[0] > 0 else 0, n[1]] for n in notes]
            plan = [(engine.transpose_chord(c, lift) if c else None, b) for c, b in plan]
    if quartet:                                    # the tag: everyone holds the last chord
        final = max((i for i, n in enumerate(notes) if n[0] > 0), default=None)
        if final is not None:
            notes[final][1] += BARBERSHOP_TAG
            at, t_chord = sum(n[1] for n in notes[:final]), 0.0
            for i, (c, b) in enumerate(plan):       # the chord under that note lasts as much longer
                if t_chord + b > at + 1e-6 or i == len(plan) - 1:
                    plan[i] = (c, b + BARBERSHOP_TAG)
                    break
                t_chord += b
    lead = {'name': 'lead', 'body': s['body'], 'gain': 1.0, 'pan': 0.0, 'notes': notes, 'syllables': sung,
            'vibrato': vibrato}
    for k in ('pressure', 'tension'):
        if k in s:
            lead[k] = s[k]
    if s.get('fx'):
        lead['fx'] = engine.FX_PRESETS.get(s['fx'], {})
    if (s.get('accent') or accent) in ('mumble', 'pyro'):       # a mumble has no words to keep clear
        lead['perform'], lead['ring'] = False, 0
    parts = [lead]
    levels = {}
    parts += harmony_parts(notes, plan, harmony, sung, vibrato, beats_per_bar, s['octave'] >= 0)
    band_list, band_levels = engine.band_parts(band, [(c, b) for c, b in plan], bpm)
    parts += band_list
    levels.update(band_levels)
    song = {'title': title or (lyrics[:40] + ('...' if len(lyrics) > 40 else '')), 'bpm': round(bpm, 2),
            'beats': beats_per_bar, 'vibrato': 14, 'reverb': 0.16, 'parts': parts,
            'lrc': [[b + lead_in, text] for b, text in lines]}
    if levels:
        song['levels'] = levels
        song['focus'] = {'on': 'lead', 'duck': 5, 'carve': 4, 'parts': [p['name'] for p in band_list]}
    pattern = engine.BAND_BEATS.get(band)
    if pattern:
        if beats_per_bar == 3:
            pattern = 'waltz'
        elif beats_per_bar == 2:
            pattern = 'march'
        song['beat'] = [{'from': 0, 'to': sum(n[1] for n in notes), 'pattern': pattern}]
        song['beat_gain'] = 0.45
    report = f"{used} of {len(syls)} syllables sung"
    if used < len(syls):
        report += " - the words were longer than the tune (it repeats up to 4 times)"
    return song, report
