"""
Chimera studio for the TTS: CHIMERA sings (chimera_engine / chimera_tunes / chimera_convert).

  Sing         words + a tune (built-in public-domain tunes, your own notes, or a freestyle melody), a singer, a band
  Songs        the song library (a folder of song files next to the TTS): listen, play in game, add to the DJ
  Convert      MusicXML sheet music and MIDI / karaoke files into songs
  Instruments  CHIMERA's animals as synths (bass, pads, leads, guitar with bends and slides, theremin, bagpipes...)
               and effects (robot, radio, megaphone, echo, hall...)
  Chat         !sing for players: "!sing words" or "!sing tune: words"

"Play in game" goes through the DJ when it can (so the music ducks under the TTS and !skipsong works); otherwise it
plays straight to the TTS output device. "Listen" plays on this PC's speakers. Settings live in config['chimera'].
"""

import os
import re
import json
import time
import wave
import random
import shutil
import logging
import tempfile
import threading
from pathlib import Path

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import numpy as np

import chimera_engine as engine
import chimera_tunes as tunes
import chimera_convert as convert

try:
    import ui_theme
except Exception:
    ui_theme = None
try:
    import pyaudio
except Exception:
    pyaudio = None
try:
    from dj_player import find_output_device, make_track
except Exception:
    find_output_device = None
    make_track = None

logger = logging.getLogger(__name__)

DEFAULTS = {
    'library': '', 'volume': 90, 'workers': 0, 'sing_via_dj': False,
    'sing_mode': 'off', 'sing_command': '!sing', 'sing_tune': 'Random', 'sing_singer': 'Random',
    'sing_band': 'A cappella', 'sing_max_chars': 150, 'sing_cooldown': 60, 'sing_admins_skip': True,
    'sing_harmony': 'Off',
}
# how the Sing tab is set; kept in the settings so the long-form box can sing with it while the window is closed
PANEL = {'tune': 'Freestyle', 'singer': 'Male', 'band': 'A cappella', 'key': 0, 'speed': 100, 'harmony': 'Off',
         'accent': 'clear', 'fx': 'None', 'custom_tune': "C4:1 D4:1 E4:1 C4:1 | E4:1 F4:1 G4:2"}
EFFECTS = list(engine.FX_PRESETS)
ACCENT_CHOICES = ['clear', 'plain', 'southern', 'strongman', 'boston', 'aussie', 'french', 'scottish', 'mumble']
EXAMPLE_TUNES = {
    'Guitar riff': "E4:.5 G4:.5 A4:1 E4:.5 G4:.5 B4:.5 A4:1.5 | E4:.5 G4:.5 A4:1 G4:.5 E4:2.5",
    'Slow melody': "C5:2 G4:1 A4:1 | E4:3 r:1 | F4:1 G4:1 A4:1 C5:1 | B4:4",
    'Spooky': "D5:2 A4:1 Bb4:1 | A4:3 F4:1 | G4:2 Bb4:1 D5:1 | C#5:4",
    'Chiptune': "C5:.5 E5:.5 G5:.5 C6:.5 B5:.5 G5:.5 E5:.5 D5:.5 | C5:.5 E5:.5 G5:.5 E5:.5 C5:2",
}


def safe_name(title):
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', '', title or '').strip().strip('.')
    return (name or 'song')[:80]


def short_title(text, words=5):
    """A song's name when none was given: its first few words, not the whole text"""
    parts = (text or '').split()
    name = ' '.join(parts[:words]).strip(' ,.;:!?')
    return (name + ('...' if len(parts) > words else '')) or 'Song'


def wav_seconds(path):
    try:
        with wave.open(str(path)) as w:
            return w.getnframes() / w.getframerate()
    except Exception:
        return None


def fmt_secs(s):
    if s is None:
        return ''
    s = int(round(s))
    return f"{s // 60}:{s % 60:02d}"


# ====================================================================================================== player
class WavPlayer:
    """Plays one WAV at a time to an output device (by name; 'Default' = Windows' default)"""

    def __init__(self):
        self._pa = None
        self._lock = threading.Lock()
        self._flag = None
        self.current = None

    def play(self, path, device='Default', volume=1.0, on_done=None):
        self.stop()
        flag = threading.Event()
        self._flag = flag
        self.current = str(path)
        threading.Thread(target=self._run, args=(str(path), device, volume, flag, on_done), daemon=True).start()

    def _run(self, path, device, volume, flag, on_done):
        stream = None
        try:
            if pyaudio is None:
                raise RuntimeError("PyAudio is missing")
            with wave.open(path) as w:
                rate, ch = w.getframerate(), w.getnchannels()
                pcm = np.frombuffer(w.readframes(w.getnframes()), dtype=np.int16)
            if abs(volume - 1.0) > 1e-3:
                pcm = np.clip(pcm.astype(np.float32) * volume, -32768, 32767).astype(np.int16)
            with self._lock:
                if self._pa is None:
                    self._pa = pyaudio.PyAudio()
                index = find_output_device(self._pa, device)[0] if find_output_device else None
                stream = self._pa.open(format=pyaudio.paInt16, channels=ch, rate=rate, output=True,
                                       output_device_index=index, frames_per_buffer=2048)
            step = 2048 * ch
            for start in range(0, len(pcm), step):
                if flag.is_set():
                    break
                stream.write(pcm[start:start + step].tobytes())
        except Exception as e:
            logger.error(f"Chimera player: {e}")
        finally:
            if stream is not None:
                try:
                    stream.stop_stream()
                    stream.close()
                except Exception:
                    pass
            if self._flag is flag:
                self.current = None
            if on_done:
                try:
                    on_done()
                except Exception:
                    pass

    def stop(self):
        if self._flag:
            self._flag.set()

    def is_playing(self):
        return self.current is not None


# ====================================================================================================== backend
class ChimeraStudio:
    """Settings, the song library, rendering, playback and !sing. Thread-safe; no Tk."""

    def __init__(self, settings, save_config, app_dir, dj=None, tts_device=None):
        self.settings = settings
        for k, v in DEFAULTS.items():
            settings.setdefault(k, v)
        self.save_config = save_config
        self.app_dir = Path(app_dir)
        self.dj = dj
        self.tts_device = tts_device or (lambda: 'Default')
        settings.setdefault('panel', {})
        self.player = WavPlayer()
        self.status = ''
        # set by the main window: sing_out(text, {'wav': path} or sing settings, username) puts a song in the speech
        # queue (it plays where the TTS voices play: no DJ, no announcement); stop_out() stops what is playing there
        self.sing_out = None
        self.stop_out = None
        self.overall = None   # set by the main window: its overall voice volume (Volume tab), 1.0 = as it is
        self._render_lock = threading.Lock()
        self._last_sing = {}
        self._sing_busy = 0
        self._sing_lock = threading.Lock()

    def get(self, key):
        return self.settings.get(key, DEFAULTS.get(key))

    def set(self, key, value):
        self.settings[key] = value
        try:
            self.save_config()
        except Exception as e:
            logger.error(f"Chimera: saving settings failed: {e}")

    def available(self):
        return engine.available()

    # -------------------------------------------------------------- library
    def library_dir(self):
        p = Path(self.get('library') or self.app_dir / 'chimera_songs')
        p.mkdir(parents=True, exist_ok=True)
        return p

    def songs(self):
        out = []
        for j in sorted(self.library_dir().glob('*.json'), key=lambda p: p.name.lower()):
            try:
                title = json.load(open(j, encoding='utf-8')).get('title') or j.stem
            except Exception:
                continue
            wav = j.with_suffix('.wav')
            rendered = wav.exists() and wav.stat().st_mtime >= j.stat().st_mtime - 1
            out.append({'title': title, 'json': j, 'wav': wav, 'rendered': rendered,
                        'seconds': wav_seconds(wav) if wav.exists() else None})
        return out

    def save_song(self, song, wav=None, title=None):
        """Store a song (and its rendered WAV / timed lyrics, if given) in the library; returns the .json path"""
        song = dict(song)
        if title:
            song['title'] = title
        base = safe_name(song.get('title'))
        folder = self.library_dir()
        path, n = folder / f"{base}.json", 2
        while path.exists():
            path = folder / f"{base} ({n}).json"
            n += 1
        with open(path, 'w', encoding='utf-8') as f:
            json.dump(song, f, ensure_ascii=False, indent=1)
        if wav and Path(wav).exists():
            shutil.copyfile(wav, path.with_suffix('.wav'))
            lrc = Path(wav).with_suffix('.lrc')
            if lrc.exists():
                shutil.copyfile(lrc, path.with_suffix('.lrc'))
            os.utime(path.with_suffix('.wav'))
        return path

    def delete_song(self, json_path):
        for ext in ('.json', '.wav', '.lrc', '.mp3'):
            p = Path(json_path).with_suffix(ext)
            if p.exists():
                p.unlink()

    def rename_song(self, json_path, title):
        json_path = Path(json_path)
        song = json.load(open(json_path, encoding='utf-8'))
        song['title'] = title
        target = json_path.with_name(safe_name(title) + '.json')
        if target != json_path and target.exists():
            raise FileExistsError(f"there's already a song called {title}")
        with open(json_path, 'w', encoding='utf-8') as f:
            json.dump(song, f, ensure_ascii=False, indent=1)
        if target != json_path:
            stamp = json_path.with_suffix('.wav').stat().st_mtime if json_path.with_suffix('.wav').exists() else None
            for ext in ('.json', '.wav', '.lrc', '.mp3'):
                p = json_path.with_suffix(ext)
                if p.exists():
                    p.rename(target.with_suffix(ext))
            if stamp is not None:                  # renaming isn't a change: keep the render counted as fresh
                os.utime(target.with_suffix('.json'), (stamp - 2, stamp - 2))
        return target

    # -------------------------------------------------------------- rendering and playback
    def temp_dir(self):
        p = Path(tempfile.gettempdir()) / 'tts_chimera_studio'
        p.mkdir(parents=True, exist_ok=True)
        return p

    def clean_temp(self, keep=30):
        try:
            files = sorted(self.temp_dir().glob('*'), key=lambda p: p.stat().st_mtime, reverse=True)
            for p in files[keep:]:
                p.unlink()
        except Exception:
            pass

    def render(self, song, out_wav, progress=None, should_stop=None, base_dir=None):
        with self._render_lock:
            return engine.render_song(song, str(out_wav), base_dir=base_dir, workers=int(self.get('workers')) or None,
                                      progress=progress, should_stop=should_stop)

    def panel(self):
        return dict(PANEL, **{k: v for k, v in (self.settings.get('panel') or {}).items() if k in PANEL})

    def sing_args(self, singer_from_voice=None, **over):
        """The Sing tab's settings as they are now, as arguments for render_words(). A Chimera voice picked elsewhere
        (the long-form box) sings as itself when a singer has that name (Male, Female, Kid, Foreman, Big Man, Giant,
        Robot); otherwise the tab's singer sings."""
        v = dict(self.panel(), **over)
        singer = singer_from_voice if singer_from_voice in tunes.SINGERS else v['singer']
        try:
            key, speed = int(float(v['key'])), float(v['speed'])
        except (TypeError, ValueError):
            key, speed = 0, 100.0
        return dict(tune=v['tune'] if v['tune'] in tunes.TUNE_NAMES + ['Custom'] else 'Freestyle',
                    singer=singer if singer in tunes.SINGERS else 'Male',
                    band=v['band'] if v['band'] in engine.BANDS else 'A cappella', key_shift=max(-12, min(12, key)),
                    tempo=max(0.5, min(1.6, speed / 100)), accent=v['accent'],
                    harmony=tunes.harmony_name(v['harmony']),
                    custom_tune=v['custom_tune'], fx=v['fx'])

    def render_words(self, text, args, progress=None, should_stop=None):
        """Sing `text` with sing_args() settings -> {'song', 'wav', 'title', 'report', 'info'}"""
        a = dict(args)
        fx = a.pop('fx', 'None')
        title = a.pop('title', None) or short_title(text)
        song, report = tunes.make_song(lyrics=text, title=title, **a)
        if fx and fx != 'None' and fx in engine.FX_PRESETS:
            song['parts'][0]['fx'] = dict(song['parts'][0].get('fx') or {}, **engine.FX_PRESETS[fx])
        out = self.temp_dir() / f"sing_{int(time.time() * 1000)}_{random.randint(0, 999):03d}.wav"
        info = self.render(song, out, progress, should_stop)
        return {'song': song, 'wav': out, 'title': song['title'], 'report': report, 'info': info}

    def render_library_song(self, json_path, progress=None, should_stop=None):
        json_path = Path(json_path)
        song = json.load(open(json_path, encoding='utf-8'))
        info = self.render(song, json_path.with_suffix('.wav'), progress, should_stop, base_dir=json_path.parent)
        return info

    def volume(self):
        """How loud songs play: the song volume, times the main window's overall voice volume"""
        level = max(0, min(150, int(self.get('volume')))) / 100
        try:
            return level * (float(self.overall()) if self.overall else 1.0)
        except Exception:
            return level

    def dj_ready(self):
        return bool(self.dj and make_track and self.dj.ffmpeg_path())

    def play_in_game(self, wav, title, requested_by=None, now=True, via_dj=False):
        """Play a WAV where players hear it. Normally it goes into the speech queue (the TTS output device: it waits
        its turn behind speech, !stop ends it, the DJ's music ducks under it, nothing announces it). via_dj puts it in
        the DJ's queue instead (now = jump that queue), marked quiet so the DJ doesn't talk over it."""
        if via_dj and self.dj_ready():
            track = make_track(title, 'file', str(wav), duration=wav_seconds(wav), requested_by=requested_by)
            track['quiet'] = True
            self.dj.add_tracks([track], front=True)
            if now:
                self.dj.play_now(0)
            return 'dj'
        if self.sing_out:
            return self.sing_out(None, {'wav': str(wav), 'title': title}, requested_by or '[Chimera]')
        self.player.play(wav, self.tts_device(), self.volume())
        return 'direct'

    def add_to_dj(self, wav, title):
        if not self.dj_ready():
            return False
        track = make_track(title, 'file', str(wav), duration=wav_seconds(wav))
        track['quiet'] = True                    # a song needs no "now playing" spoken over its first line
        self.dj.add_tracks([track])
        return True

    def listen(self, wav):
        self.player.play(wav, 'Default', self.volume())

    def stop(self):
        self.player.stop()
        if self.stop_out:
            try:
                self.stop_out()
            except Exception as e:
                logger.error(f"Chimera: stopping in-game sound failed: {e}")

    # -------------------------------------------------------------- !sing
    def is_sing_command(self, message):
        if self.get('sing_mode') == 'off':
            return False
        cmd = (self.get('sing_command') or '!sing').strip().lower()
        low = message.strip().lower()
        return low == cmd or low.startswith(cmd + ' ')

    def sing_allowed(self, is_admin):
        mode = self.get('sing_mode')
        return mode == 'everyone' or (mode == 'admins' and is_admin)

    def chat_sing(self, user, message, is_admin, reply):
        """'!sing words' or '!sing tune: words' -> a song played in game (in turn with the speech, or through the DJ
        when the Chat tab says so). reply(text) answers."""
        if not self.sing_allowed(is_admin) or not self.available():
            return
        cmd = (self.get('sing_command') or '!sing').strip()
        text = message.strip()[len(cmd):].strip()
        if not text:
            reply(f"{cmd} <words> or {cmd} <tune>: <words>")
            return
        now = time.time()
        wait = float(self.get('sing_cooldown')) - (now - self._last_sing.get(user, 0))
        if wait > 0 and not (is_admin and self.get('sing_admins_skip')):
            reply(f"{user} can sing again in {int(wait) + 1} s")
            return
        with self._sing_lock:
            if self._sing_busy >= 2:
                reply("Chimera is busy singing - try again in a moment")
                return
            self._sing_busy += 1
        self._last_sing[user] = now
        tune = self.get('sing_tune')
        m = re.match(r'([^:]{2,30}):\s*(.+)$', text)
        if m:
            wanted = m.group(1).strip().lower()
            found = next((t for t in tunes.TUNE_NAMES if t.lower().startswith(wanted) or wanted in t.lower()), None)
            if found:
                tune, text = found, m.group(2)
        text = text[:int(self.get('sing_max_chars'))]
        if tune == 'Random':
            tune = random.choice([t for t in tunes.TUNE_NAMES if t != 'Shave and a Haircut'])
        singer = self.get('sing_singer')
        if singer == 'Random':
            singer = random.choice([s for s in tunes.SINGERS if s != 'Mumble'])
        band = self.get('sing_band')

        def work():
            try:
                song, _ = tunes.make_song(text, tune, singer, band, harmony=self.get('sing_harmony'),
                                          title=f"{user} - {tune}")
                out = self.temp_dir() / f"sing_{int(now * 1000)}.wav"
                self.render(song, out)
                where = self.play_in_game(out, f"{user} sings", requested_by=user, now=False,
                                          via_dj=bool(self.get('sing_via_dj')))
                reply(f"{user}'s song ({tune}, {singer}) is " + ("next in the DJ queue" if where == 'dj' else "coming up"))
                self.clean_temp()
            except Exception as e:
                logger.error(f"!sing for {user} failed: {e}")
                reply(f"couldn't sing that: {e}")
            finally:
                with self._sing_lock:
                    self._sing_busy -= 1
        threading.Thread(target=work, daemon=True).start()


# ====================================================================================================== window
class ChimeraWindow:
    """The 🎤 Chimera window. GUI thread only; renders run in a worker thread that the window polls."""

    def __init__(self, root, studio, on_close=None):
        self.studio = studio
        self._on_close = on_close
        self.job = None              # {'thread', 'stop', 'progress' (0..1), 'text', 'done', 'result', 'error', 'then'}
        self.results = {}            # tab -> {'song', 'wav', 'title'}
        self._poll_job = None
        self.win = tk.Toplevel(root)
        self.win.title("Chimera - sing, convert, instruments")
        if ui_theme:
            ui_theme.size_window(self.win, 980, 760, root, minsize=(760, 600))
        else:
            self.win.geometry("980x760")
            self.win.minsize(760, 600)
        self.win.protocol("WM_DELETE_WINDOW", self.close)

        top = ttk.Frame(self.win)
        top.pack(fill=tk.X, padx=10, pady=(10, 0))
        ttk.Label(top, style='Hint.TLabel', wraplength=900, justify=tk.LEFT, text=(
            "CHIMERA is a simulated human voice (lungs, vocal folds, a moving mouth - Jameson Hodge, MIT licence): it "
            "sings your words, and its animals play as synth instruments. 'Preview' plays on this PC only; 'in game' "
            "plays where your TTS voices play, in turn with the speech. Rendering runs at low priority so the game "
            "keeps its speed.")).pack(anchor='w')
        if not studio.available():
            ttk.Label(top, text="chimera.exe is missing - reinstall TF2Speech.").pack(anchor='w')

        self.nb = ttk.Notebook(self.win)
        self.nb.pack(fill=tk.BOTH, expand=True, padx=10, pady=6)
        self._build_sing()
        self._build_songs()
        self._build_convert()
        self._build_instruments()
        self._build_chat()

        bottom = ttk.Frame(self.win)
        bottom.pack(fill=tk.X, padx=10, pady=(0, 10))
        self.progress = ttk.Progressbar(bottom, mode='determinate', maximum=1.0, length=220)
        self.progress.pack(side=tk.LEFT)
        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(bottom, textvariable=self.status_var).pack(side=tk.LEFT, padx=8)
        self.cancel_btn = ttk.Button(bottom, text="Cancel", command=self.cancel, state=tk.DISABLED)
        self.cancel_btn.pack(side=tk.RIGHT)
        ttk.Button(bottom, text="■ Stop sound", command=self.studio.stop).pack(side=tk.RIGHT, padx=6)
        # songs only: the voices' own volume is on the main window's Volume tab (so is this slider)
        ttk.Label(bottom, text="Song volume").pack(side=tk.RIGHT, padx=(12, 2))
        self.volume_var = tk.IntVar(value=int(studio.get('volume')))
        ttk.Scale(bottom, from_=0, to=150, variable=self.volume_var, orient=tk.HORIZONTAL, length=130,
                  command=lambda v: self._volume_changed()).pack(side=tk.RIGHT)
        self.refresh_songs()
        self._poll()

    # -------------------------------------------------------------- small helpers
    def _row(self, parent, pady=3):
        row = ttk.Frame(parent)
        row.pack(fill=tk.X, padx=8, pady=pady)
        return row

    def _combo(self, parent, var, values, width=18):
        c = ttk.Combobox(parent, textvariable=var, values=values, state='readonly', width=width)
        c.pack(side=tk.LEFT, padx=(4, 12))
        return c

    def _volume_changed(self):
        v = int(self.volume_var.get())
        if v != self.studio.get('volume'):
            self.studio.settings['volume'] = v
            if getattr(self, '_vol_job', None):
                self.win.after_cancel(self._vol_job)
            self._vol_job = self.win.after(600, self.studio.save_config)

    def _action_row(self, parent, tab):
        row = self._row(parent, pady=(6, 4))
        ttk.Button(row, text="🎧 Preview (only you)", command=lambda: self.listen(tab)).pack(side=tk.LEFT)
        ttk.Button(row, text="🎮 Play in game", command=lambda: self.play_in_game(tab)).pack(side=tk.LEFT, padx=6)
        ttk.Button(row, text="💾 Save to Songs", command=lambda: self.save(tab)).pack(side=tk.LEFT)
        return row

    # -------------------------------------------------------------- Sing tab
    def _build_sing(self):
        tab = ttk.Frame(self.nb)
        self.nb.add(tab, text="Sing")
        p = self.studio.panel()
        ttk.Label(tab, text="Words:").pack(anchor='w', padx=8, pady=(8, 0))
        self.sing_text = tk.Text(tab, height=6, wrap=tk.WORD, undo=True)
        self.sing_text.pack(fill=tk.X, padx=8, pady=2)
        row = self._row(tab)
        ttk.Label(row, text="Tune").pack(side=tk.LEFT)
        self.tune_var = tk.StringVar(value=p['tune'])
        self._combo(row, self.tune_var, tunes.TUNE_NAMES + ['Custom'], 20).bind(
            '<<ComboboxSelected>>', lambda e: self._tune_changed())
        ttk.Button(row, text="Use the tune's words", command=self._tune_words).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Label(row, text="Singer").pack(side=tk.LEFT)
        self.singer_var = tk.StringVar(value=p['singer'])
        self._combo(row, self.singer_var, list(tunes.SINGERS), 12)
        ttk.Label(row, text="Band").pack(side=tk.LEFT)
        self.band_var = tk.StringVar(value=p['band'])
        self._combo(row, self.band_var, list(engine.BANDS), 12)
        row = self._row(tab)
        ttk.Label(row, text="Key (semitones)").pack(side=tk.LEFT)
        self.key_var = tk.StringVar(value=str(p['key']))
        ttk.Spinbox(row, from_=-12, to=12, increment=1, width=4, textvariable=self.key_var).pack(side=tk.LEFT, padx=(4, 12))
        ttk.Label(row, text="Speed %").pack(side=tk.LEFT)
        self.speed_var = tk.StringVar(value=str(p['speed']))
        ttk.Spinbox(row, from_=50, to=160, increment=5, width=5, textvariable=self.speed_var).pack(side=tk.LEFT, padx=(4, 12))
        ttk.Label(row, text="Harmony").pack(side=tk.LEFT)
        self.harmony_var = tk.StringVar(value=tunes.harmony_name(p['harmony']))
        self._combo(row, self.harmony_var, tunes.HARMONY_NAMES, 19)
        ttk.Label(row, text="Accent").pack(side=tk.LEFT)
        self.accent_var = tk.StringVar(value=p['accent'])
        self._combo(row, self.accent_var, ACCENT_CHOICES, 10)
        ttk.Label(row, text="Effect").pack(side=tk.LEFT)
        self.sing_fx_var = tk.StringVar(value=p['fx'])
        self._combo(row, self.sing_fx_var, EFFECTS, 11)
        row = self._row(tab)
        ttk.Label(row, text="Custom tune").pack(side=tk.LEFT)
        self.custom_tune_var = tk.StringVar(value=p['custom_tune'])
        self.custom_tune_entry = ttk.Entry(row, textvariable=self.custom_tune_var, width=70, state=tk.DISABLED)
        self.custom_tune_entry.pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)
        ttk.Label(tab, style='Hint.TLabel', wraplength=900, justify=tk.LEFT, text=(
            "Custom tune: NOTE:BEATS with | between phrases (C4:1 = middle C for one beat, F#4:.5, Bb3:2, r:1 = a rest). "
            "Written for a female voice; male singers sing it an octave lower. Freestyle makes up a melody that fits "
            "your words. Words longer than a tune repeat it (up to 4 times). The words go onto a tune one line of it "
            "at a time: a comma, a full stop or a new line in your words is where a line of the tune can end.")
        ).pack(anchor='w', padx=8)
        row = self._row(tab, pady=(8, 4))
        ttk.Button(row, text="🎤 Sing in game", command=self.sing).pack(side=tk.LEFT)
        ttk.Button(row, text="🎧 Preview (only you)", command=self.preview).pack(side=tk.LEFT, padx=6)
        ttk.Button(row, text="💾 Save to Songs", command=lambda: self._ensure_sing(lambda r: self.save('sing'))).pack(side=tk.LEFT)
        ttk.Label(row, text="Name (for saving)").pack(side=tk.LEFT, padx=(14, 2))
        self.sing_title_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.sing_title_var, width=26).pack(side=tk.LEFT, padx=4)
        ttk.Label(tab, style='Hint.TLabel', wraplength=900, justify=tk.LEFT, text=(
            "Both buttons sing the words with the settings above as they are now: change anything and the next press "
            "sings it again. 'Sing in game' plays where your TTS voices play, so players hear it; it waits its turn "
            "behind speech and !stop ends it. The long-form box on the main window sings too: pick a Chimera voice "
            "there and tick 'Sing it' - it uses the tune, band and other settings chosen here.")).pack(anchor='w', padx=8)
        self.sing_report = ttk.Label(tab, text="", style='Hint.TLabel', wraplength=900, justify=tk.LEFT)
        self.sing_report.pack(anchor='w', padx=8)
        self._tune_changed()
        self._tune_words()
        for var in (self.tune_var, self.singer_var, self.band_var, self.key_var, self.speed_var, self.harmony_var,
                    self.accent_var, self.sing_fx_var, self.custom_tune_var):
            var.trace_add('write', lambda *a: self._panel_changed())

    def _panel_changed(self):
        """Keep the Sing tab's settings in the config (the long-form box sings with them)"""
        try:
            self.studio.settings['panel'] = {
                'tune': self.tune_var.get(), 'singer': self.singer_var.get(), 'band': self.band_var.get(),
                'key': self.key_var.get(), 'speed': self.speed_var.get(), 'harmony': self.harmony_var.get(),
                'accent': self.accent_var.get(), 'fx': self.sing_fx_var.get(), 'custom_tune': self.custom_tune_var.get()}
        except tk.TclError:
            return
        if getattr(self, '_panel_job', None):
            self.win.after_cancel(self._panel_job)
        self._panel_job = self.win.after(700, self.studio.save_config)

    def _tune_changed(self):
        self.custom_tune_entry.config(state=tk.NORMAL if self.tune_var.get() == 'Custom' else tk.DISABLED)

    def _tune_words(self):
        words = tunes.TUNES.get(self.tune_var.get(), {}).get('words') or (
            "Push the cart, push the cart, we are almost at the end. Medic, I need healing, and the sentry's on the "
            "hill. Good game, everyone!")
        self.sing_text.delete('1.0', tk.END)
        self.sing_text.insert('1.0', words)

    def _sing_request(self):
        words = self.sing_text.get('1.0', tk.END).strip()
        if not words:
            self.status_var.set("Type some words first")
            return None
        try:
            key, speed = int(float(self.key_var.get())), float(self.speed_var.get())
        except ValueError:
            self.status_var.set("Key and speed must be numbers")
            return None
        args = self.studio.sing_args(tune=self.tune_var.get(), singer=self.singer_var.get(), band=self.band_var.get(),
                                     key=key, speed=speed, accent=self.accent_var.get(),
                                     harmony=self.harmony_var.get(), fx=self.sing_fx_var.get(),
                                     custom_tune=self.custom_tune_var.get())
        args['title'] = self.sing_title_var.get().strip() or None
        return words, args

    def _ensure_sing(self, then):
        """The words sung with the settings as they are NOW: the last render is reused only if nothing changed"""
        req = self._sing_request()
        if not req:
            return
        words, args = req
        sig = json.dumps([words, args], sort_keys=True)
        have = self.results.get('sing')
        if have and have.get('sig') == sig and Path(have['wav']).exists():
            then(have)
            return

        def work(progress, stop):
            r = self.studio.render_words(words, args, progress, stop)
            r['sig'] = sig
            return r

        def done(r):
            self.results['sing'] = r
            info = r['info']
            self.sing_report.config(text=f"{r.get('report', '')} - {info['seconds']:.0f} s of song in {info['took']:.0f} s")
            then(r)
        self.run_job("Singing", work, then=done)

    def sing(self):
        """Sing the words in game (where the TTS voices play)"""
        self._ensure_sing(lambda r: self.play_in_game('sing'))

    def preview(self):
        """Sing the words on this PC only"""
        self._ensure_sing(lambda r: self.studio.listen(r['wav']))

    # -------------------------------------------------------------- Songs tab
    def _build_songs(self):
        tab = ttk.Frame(self.nb)
        self.nb.add(tab, text="Songs")
        row = self._row(tab, pady=(8, 3))
        ttk.Label(row, text="Folder:").pack(side=tk.LEFT)
        self.folder_var = tk.StringVar(value=str(self.studio.library_dir()))
        ttk.Label(row, textvariable=self.folder_var).pack(side=tk.LEFT, padx=4)
        ttk.Button(row, text="Open folder", command=lambda: os.startfile(self.studio.library_dir())).pack(side=tk.RIGHT)
        ttk.Button(row, text="Change...", command=self._change_folder).pack(side=tk.RIGHT, padx=6)
        frame = ttk.Frame(tab)
        frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)
        self.songs_tree = ttk.Treeview(frame, columns=('title', 'length', 'state'), show='headings', selectmode='browse')
        for col, text, width in (('title', 'Song', 420), ('length', 'Length', 80), ('state', '', 140)):
            self.songs_tree.heading(col, text=text)
            self.songs_tree.column(col, width=width, stretch=(col == 'title'))
        bar = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=self.songs_tree.yview)
        self.songs_tree.configure(yscrollcommand=bar.set)
        bar.pack(side=tk.RIGHT, fill=tk.Y)
        self.songs_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.songs_tree.bind('<Double-1>', lambda e: self.song_listen())
        row = self._row(tab, pady=(4, 2))
        ttk.Button(row, text="▶ Listen", command=self.song_listen).pack(side=tk.LEFT)
        ttk.Button(row, text="🎮 Play in game", command=self.song_play).pack(side=tk.LEFT, padx=6)
        ttk.Button(row, text="➕ Add to DJ queue", command=self.song_to_dj).pack(side=tk.LEFT)
        ttk.Button(row, text="↻ Render again", command=lambda: self.song_render(force=True)).pack(side=tk.LEFT, padx=6)
        row = self._row(tab, pady=(2, 8))
        ttk.Button(row, text="Rename", command=self.song_rename).pack(side=tk.LEFT)
        ttk.Button(row, text="Delete", command=self.song_delete).pack(side=tk.LEFT, padx=6)
        ttk.Button(row, text="Import...", command=self.song_import).pack(side=tk.LEFT)
        ttk.Button(row, text="Refresh", command=self.refresh_songs).pack(side=tk.LEFT, padx=6)
        ttk.Label(tab, style='Hint.TLabel', wraplength=900, justify=tk.LEFT, text=(
            "Each song is a .json file (the notes, words and instruments) with its rendered .wav and timed lyrics "
            ".lrc beside it. Import takes song files, MusicXML and MIDI (those open in Convert). The album's song "
            "files work too.")).pack(anchor='w', padx=8, pady=(0, 6))

    def _change_folder(self):
        folder = filedialog.askdirectory(parent=self.win, title="Folder for Chimera songs",
                                         initialdir=str(self.studio.library_dir()))
        if folder:
            self.studio.set('library', folder)
            self.folder_var.set(str(self.studio.library_dir()))
            self.refresh_songs()

    def refresh_songs(self):
        self._songs = {}
        self.songs_tree.delete(*self.songs_tree.get_children())
        for s in self.studio.songs():
            iid = self.songs_tree.insert('', tk.END, values=(s['title'], fmt_secs(s['seconds']),
                                                             'ready' if s['rendered'] else 'not rendered yet'))
            self._songs[iid] = s

    def _selected_song(self):
        sel = self.songs_tree.selection()
        if not sel:
            self.status_var.set("Pick a song first")
            return None
        return self._songs.get(sel[0])

    def song_render(self, force=False, then=None):
        s = self._selected_song()
        if not s:
            return
        if s['rendered'] and not force:
            if then:
                then(s)
            return

        def work(progress, stop):
            return self.studio.render_library_song(s['json'], progress, stop)

        def done(info):
            self.refresh_songs()
            fresh = next((x for x in self._songs.values() if x['json'] == s['json']), s)
            if then:
                then(fresh)
        self.run_job(f"Rendering {s['title']}", work, then=done)

    def song_listen(self):
        self.song_render(then=lambda s: self.studio.listen(s['wav']))

    def song_play(self):
        def go(s):
            where = self.studio.play_in_game(s['wav'], s['title'])
            self.status_var.set(f"{s['title']}: " + ("playing through the DJ" if where == 'dj' else "playing in game"))
        self.song_render(then=go)

    def song_to_dj(self):
        def go(s):
            if self.studio.add_to_dj(s['wav'], s['title']):
                self.status_var.set(f"{s['title']} added to the DJ queue")
            else:
                self.status_var.set("The DJ needs ffmpeg (DJ window > Download ffmpeg) and 'Play in game through the "
                                    "DJ' on (Chat tab)")
        self.song_render(then=go)

    def song_rename(self):
        s = self._selected_song()
        if not s:
            return
        from tkinter import simpledialog
        title = simpledialog.askstring("Rename", "New name:", initialvalue=s['title'], parent=self.win)
        if title and title.strip():
            try:
                self.studio.rename_song(s['json'], title.strip())
            except Exception as e:
                messagebox.showerror("Rename", str(e), parent=self.win)
            self.refresh_songs()

    def song_delete(self):
        s = self._selected_song()
        if not s:
            return
        if messagebox.askyesno("Delete song", f"Delete \"{s['title']}\" (its song file, sound and lyrics)? This "
                                              "can't be undone.", parent=self.win):
            self.studio.delete_song(s['json'])
            self.refresh_songs()

    def song_import(self):
        paths = filedialog.askopenfilenames(parent=self.win, title="Import songs", filetypes=[
            ("Songs and music", "*.json *.musicxml *.xml *.mxl *.mid *.midi *.kar"), ("All files", "*.*")])
        music = []
        for p in paths:
            if p.lower().endswith('.json'):
                try:
                    song = json.load(open(p, encoding='utf-8'))
                    problems = engine.check_song(song)
                    if problems:
                        raise ValueError('; '.join(problems))
                    if song.get('backing', {}).get('file') and not os.path.isabs(song['backing']['file']):
                        song['backing']['file'] = os.path.join(os.path.dirname(p), song['backing']['file'])
                    self.studio.save_song(song, title=song.get('title') or Path(p).stem)
                except Exception as e:
                    messagebox.showerror("Import", f"{os.path.basename(p)}: {e}", parent=self.win)
            else:
                music.append(p)
        self.refresh_songs()
        if music:
            self.conv_file_var.set(music[0])
            self._conv_file_changed()
            self.nb.select(2)

    # -------------------------------------------------------------- Convert tab
    def _build_convert(self):
        tab = ttk.Frame(self.nb)
        self.nb.add(tab, text="Convert")
        row = self._row(tab, pady=(8, 3))
        ttk.Label(row, text="File").pack(side=tk.LEFT)
        self.conv_file_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.conv_file_var, width=70).pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)
        ttk.Button(row, text="Browse...", command=self._conv_browse).pack(side=tk.LEFT)
        self.conv_info = ttk.Label(tab, text="MusicXML (.musicxml .xml .mxl) or MIDI / karaoke (.mid .midi .kar)",
                                   style='Hint.TLabel', wraplength=900, justify=tk.LEFT)
        self.conv_info.pack(anchor='w', padx=8)
        row = self._row(tab)
        ttk.Label(row, text="Melody (MIDI)").pack(side=tk.LEFT)
        self.conv_track_var = tk.StringVar(value='Automatic')
        self.conv_track_combo = self._combo(row, self.conv_track_var, ['Automatic'], 60)
        self._conv_tracks = {}
        row = self._row(tab)
        ttk.Label(row, text="Lead voice").pack(side=tk.LEFT)
        self.conv_voice_var = tk.StringVar(value='Automatic')
        self._combo(row, self.conv_voice_var, ['Automatic'] + list(tunes.SINGERS), 12)
        ttk.Label(row, text="Transpose").pack(side=tk.LEFT)
        self.conv_transpose_var = tk.StringVar(value='0')
        ttk.Spinbox(row, from_=-24, to=24, increment=1, width=4, textvariable=self.conv_transpose_var).pack(
            side=tk.LEFT, padx=(4, 12))
        ttk.Label(row, text="Tempo (bpm, blank = the file's)").pack(side=tk.LEFT)
        self.conv_bpm_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.conv_bpm_var, width=6).pack(side=tk.LEFT, padx=(4, 12))
        ttk.Label(row, text="Verses (e.g. 1,2)").pack(side=tk.LEFT)
        self.conv_verses_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.conv_verses_var, width=8).pack(side=tk.LEFT, padx=4)
        row = self._row(tab)
        self.conv_piano_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(row, text="Piano accompaniment (the score's piano / the MIDI's other tracks)",
                        variable=self.conv_piano_var).pack(side=tk.LEFT)
        self.conv_beat_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(row, text="Drums (the MIDI's drum track, or a beat)", variable=self.conv_beat_var).pack(
            side=tk.LEFT, padx=12)
        row = self._row(tab)
        ttk.Label(row, text="Respell (word=respelling, ...)").pack(side=tk.LEFT)
        self.conv_spell_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.conv_spell_var, width=50).pack(side=tk.LEFT, padx=4)
        ttk.Label(tab, text="A MIDI file without words: type words to sing, or pick an instrument to play the melody",
                  style='Hint.TLabel').pack(anchor='w', padx=8, pady=(6, 0))
        self.conv_words = tk.Text(tab, height=3, wrap=tk.WORD)
        self.conv_words.pack(fill=tk.X, padx=8, pady=2)
        row = self._row(tab)
        ttk.Label(row, text="Instrument").pack(side=tk.LEFT)
        self.conv_inst_var = tk.StringVar(value='(sing)')
        self._combo(row, self.conv_inst_var, ['(sing)'] + list(engine.INSTRUMENTS), 18)
        ttk.Button(row, text="🔄 Convert and render", command=self.do_convert).pack(side=tk.LEFT, padx=12)
        self._action_row(tab, 'convert')
        self.conv_report = ttk.Label(tab, text="", style='Hint.TLabel', wraplength=900, justify=tk.LEFT)
        self.conv_report.pack(anchor='w', padx=8)

    def _conv_browse(self):
        p = filedialog.askopenfilename(parent=self.win, title="Sheet music or MIDI", filetypes=[
            ("Music", "*.musicxml *.xml *.mxl *.mid *.midi *.kar"), ("All files", "*.*")])
        if p:
            self.conv_file_var.set(p)
            self._conv_file_changed()

    def _conv_file_changed(self):
        p = self.conv_file_var.get()
        self._conv_tracks = {}
        values = ['Automatic']
        if p.lower().endswith(('.mid', '.midi', '.kar')):
            try:
                choices, has_words, bpm, ts = convert.midi_summary(p)
                for key, label in choices:
                    self._conv_tracks[label] = key
                    values.append(label)
                self.conv_info.config(text=f"MIDI: {len(choices)} tracks with notes, {bpm:g} bpm, {ts[0]}/{ts[1]}, "
                                           + ("has words (karaoke)" if has_words else "no words"))
                self.conv_beat_var.set(True)
            except Exception as e:
                self.conv_info.config(text=f"Can't read that MIDI file: {e}")
        elif p:
            self.conv_info.config(text="MusicXML score")
            self.conv_beat_var.set(False)
        self.conv_track_combo['values'] = values
        self.conv_track_var.set('Automatic')

    def do_convert(self):
        p = self.conv_file_var.get().strip().strip('"')
        if not p or not os.path.exists(p):
            self.status_var.set("Pick a file first")
            return
        try:
            bpm = float(self.conv_bpm_var.get()) if self.conv_bpm_var.get().strip() else None
            verses = [int(v) for v in re.findall(r'\d+', self.conv_verses_var.get())] or None
            transpose = int(float(self.conv_transpose_var.get()))
        except ValueError:
            self.status_var.set("Tempo, transpose and verses must be numbers")
            return
        spell = dict(x.split('=', 1) for x in self.conv_spell_var.get().split(',') if '=' in x)
        voice = self.conv_voice_var.get()
        body = None if voice == 'Automatic' else tunes.SINGERS[voice]['body']
        inst = self.conv_inst_var.get()
        args = dict(transpose=transpose, bpm=bpm, lead_body=body, verses=verses, beat=self.conv_beat_var.get(),
                    piano=self.conv_piano_var.get(), spell=spell,
                    lyrics=self.conv_words.get('1.0', tk.END).strip() or None,
                    instrument=None if inst == '(sing)' else inst,
                    melody_track=self._conv_tracks.get(self.conv_track_var.get()))

        def work(progress, stop):
            song, report = convert.convert(p, **args)
            out = self.studio.temp_dir() / f"convert_{int(time.time() * 1000)}.wav"
            info = self.studio.render(song, out, progress, stop, base_dir=os.path.dirname(p))
            return {'song': song, 'wav': out, 'title': song['title'], 'report': ' | '.join(report), 'info': info}
        self.run_job("Converting", work, then=lambda r: self._done('convert', r, self.conv_report))

    # -------------------------------------------------------------- Instruments tab
    def _build_instruments(self):
        tab = ttk.Frame(self.nb)
        self.nb.add(tab, text="Instruments")
        ttk.Label(tab, style='Hint.TLabel', wraplength=900, justify=tk.LEFT, text=(
            "CHIMERA's animals played as synths: the seal is in tune from low bass to C5 (bass, pads, leads, guitar, "
            "bugle, harmonica, theremin, bagpipe), the songbird from A4 up (chip arps, whistle, chimes, music box), the "
            "alligator only low (sub bass, didgeridoo). Lead guitar bends into long notes, slides between close notes "
            "and adds vibrato - the way people play CHIMERA's plugin with MPE guitar controllers. Voices can be "
            "instruments too (doo horns, ooh choir).")).pack(anchor='w', padx=8, pady=(8, 2))
        row = self._row(tab)
        ttk.Label(row, text="Instrument").pack(side=tk.LEFT)
        self.inst_var = tk.StringVar(value='Lead guitar')
        self._combo(row, self.inst_var, list(engine.INSTRUMENTS), 18)
        ttk.Label(row, text="Effect").pack(side=tk.LEFT)
        self.inst_fx_var = tk.StringVar(value='None')
        self._combo(row, self.inst_fx_var, EFFECTS, 11)
        ttk.Label(row, text="Band").pack(side=tk.LEFT)
        self.inst_band_var = tk.StringVar(value='Rock band')
        self._combo(row, self.inst_band_var, list(engine.BANDS), 12)
        ttk.Label(row, text="Tempo").pack(side=tk.LEFT)
        self.inst_bpm_var = tk.StringVar(value='110')
        ttk.Spinbox(row, from_=40, to=240, increment=5, width=5, textvariable=self.inst_bpm_var).pack(side=tk.LEFT, padx=4)
        row = self._row(tab)
        ttk.Label(row, text="Tune").pack(side=tk.LEFT)
        self.inst_tune_var = tk.StringVar(value=EXAMPLE_TUNES['Guitar riff'])
        ttk.Entry(row, textvariable=self.inst_tune_var, width=80).pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)
        row = self._row(tab)
        ttk.Label(row, text="Examples:").pack(side=tk.LEFT)
        for name, text in EXAMPLE_TUNES.items():
            ttk.Button(row, text=name, command=lambda t=text: self.inst_tune_var.set(t)).pack(side=tk.LEFT, padx=3)
        ttk.Label(row, text="  or a built-in tune:").pack(side=tk.LEFT)
        self.inst_builtin_var = tk.StringVar(value='')
        c = self._combo(row, self.inst_builtin_var, [t for t in tunes.TUNE_NAMES if t != 'Freestyle'], 16)
        c.bind('<<ComboboxSelected>>', lambda e: self._inst_builtin())
        row = self._row(tab)
        ttk.Button(row, text="🎸 Play it", command=self.play_instrument).pack(side=tk.LEFT)
        self._action_row(tab, 'instrument')
        self.inst_report = ttk.Label(tab, text="", style='Hint.TLabel', wraplength=900, justify=tk.LEFT)
        self.inst_report.pack(anchor='w', padx=8)
        ttk.Label(tab, style='Hint.TLabel', wraplength=900, justify=tk.LEFT, text=(
            "Effects: Robot (ring modulator + metal comb), Radio, Megaphone, Telephone, 8-bit, Alien, Echo, Hall, "
            "Cave, Ghost, Underwater, Distorted. They work on the Sing tab and the [Chimera] TTS voices too.")).pack(
            anchor='w', padx=8, pady=(8, 0))

    def _inst_builtin(self):
        name = self.inst_builtin_var.get()
        if name in tunes.TUNES:
            self.inst_tune_var.set(' | '.join(tunes.TUNES[name]['phrases']))
            self.inst_bpm_var.set(str(tunes.TUNES[name]['bpm']))

    def play_instrument(self):
        inst_name, fx, band = self.inst_var.get(), self.inst_fx_var.get(), self.inst_band_var.get()
        try:
            bpm = float(self.inst_bpm_var.get())
            phrases = [engine.parse_tune(p) for p in self.inst_tune_var.get().split('|') if p.strip()]
        except ValueError as e:
            self.status_var.set(str(e))
            return
        if not phrases:
            self.status_var.set("Type a tune first")
            return

        def work(progress, stop):
            notes = [n for p in phrases for n in p]
            song = make_instrumental(notes, inst_name, band, bpm, fx)
            out = self.studio.temp_dir() / f"inst_{int(time.time() * 1000)}.wav"
            info = self.studio.render(song, out, progress, stop)
            return {'song': song, 'wav': out, 'title': song['title'], 'report': f"{inst_name} with {band}", 'info': info}
        self.run_job("Playing", work, then=lambda r: self._done('instrument', r, self.inst_report))

    # -------------------------------------------------------------- Chat tab
    def _build_chat(self):
        tab = ttk.Frame(self.nb)
        self.nb.add(tab, text="Chat (!sing)")
        s = self.studio
        box = ttk.LabelFrame(tab, text="Players can make CHIMERA sing")
        box.pack(fill=tk.X, padx=8, pady=8)
        row = self._row(box)
        ttk.Label(row, text="Who").pack(side=tk.LEFT)
        self.sing_mode_var = tk.StringVar(value=s.get('sing_mode'))
        for value, text in (('off', 'Off'), ('admins', 'Admins only'), ('everyone', 'Everyone')):
            ttk.Radiobutton(row, text=text, value=value, variable=self.sing_mode_var,
                            command=lambda: s.set('sing_mode', self.sing_mode_var.get())).pack(side=tk.LEFT, padx=4)
        ttk.Label(row, text="   Command").pack(side=tk.LEFT)
        self.sing_cmd_var = tk.StringVar(value=s.get('sing_command'))
        e = ttk.Entry(row, textvariable=self.sing_cmd_var, width=10)
        e.pack(side=tk.LEFT, padx=4)
        e.bind('<FocusOut>', lambda ev: self._save_cmd())
        e.bind('<Return>', lambda ev: self._save_cmd())
        row = self._row(box)
        ttk.Label(row, text="Tune").pack(side=tk.LEFT)
        self.sing_tune_set = tk.StringVar(value=s.get('sing_tune'))
        self._combo(row, self.sing_tune_set, ['Random'] + tunes.TUNE_NAMES, 18).bind(
            '<<ComboboxSelected>>', lambda ev: s.set('sing_tune', self.sing_tune_set.get()))
        ttk.Label(row, text="Singer").pack(side=tk.LEFT)
        self.sing_singer_set = tk.StringVar(value=s.get('sing_singer'))
        self._combo(row, self.sing_singer_set, ['Random'] + list(tunes.SINGERS), 12).bind(
            '<<ComboboxSelected>>', lambda ev: s.set('sing_singer', self.sing_singer_set.get()))
        ttk.Label(row, text="Band").pack(side=tk.LEFT)
        self.sing_band_set = tk.StringVar(value=s.get('sing_band'))
        self._combo(row, self.sing_band_set, list(engine.BANDS), 12).bind(
            '<<ComboboxSelected>>', lambda ev: s.set('sing_band', self.sing_band_set.get()))
        ttk.Label(row, text="Harmony").pack(side=tk.LEFT)
        self.sing_harmony_set = tk.StringVar(value=tunes.harmony_name(s.get('sing_harmony')))
        self._combo(row, self.sing_harmony_set, tunes.HARMONY_NAMES, 19).bind(
            '<<ComboboxSelected>>', lambda ev: s.set('sing_harmony', self.sing_harmony_set.get()))
        row = self._row(box)
        ttk.Label(row, text="Longest words (characters)").pack(side=tk.LEFT)
        self.sing_max_var = tk.StringVar(value=str(s.get('sing_max_chars')))
        self._spin(row, self.sing_max_var, 20, 400, 10, lambda: self._save_int('sing_max_chars', self.sing_max_var))
        ttk.Label(row, text="Cooldown per player (s)").pack(side=tk.LEFT, padx=(12, 0))
        self.sing_cd_var = tk.StringVar(value=str(s.get('sing_cooldown')))
        self._spin(row, self.sing_cd_var, 0, 3600, 10, lambda: self._save_int('sing_cooldown', self.sing_cd_var))
        self.sing_admin_var = tk.BooleanVar(value=s.get('sing_admins_skip'))
        ttk.Checkbutton(row, text="Admins skip the cooldown", variable=self.sing_admin_var,
                        command=lambda: s.set('sing_admins_skip', self.sing_admin_var.get())).pack(side=tk.LEFT, padx=12)
        ttk.Label(box, style='Hint.TLabel', wraplength=880, justify=tk.LEFT, text=(
            "In chat: \"!sing gg everyone, nice game\" sings it to the tune above; \"!sing jingle: words\" picks a tune "
            "by name (twinkle, jingle, birthday, daisy, sailor, ode, row, frere, korobeiniki, freestyle...). The song "
            "plays where the voices play, in turn with the speech, so !stop ends it (or it goes into the DJ's queue: "
            "see below). Blocked, muted and spamming players can't use it; Private Mode = admins only. Two songs can "
            "be rendering at once; more are turned away. What a player is told (coming up, cooldown, busy) only shows "
            "in TF2Speech's window. Harmony adds voices that sing along under or over the lead; each one makes the "
            "song take longer to prepare.")).pack(
            anchor='w', padx=8, pady=(2, 8))
        box = ttk.LabelFrame(tab, text="Playback and rendering")
        box.pack(fill=tk.X, padx=8, pady=4)
        row = self._row(box)
        self.via_dj_var = tk.BooleanVar(value=bool(s.get('sing_via_dj')))
        ttk.Checkbutton(row, text="Put !sing songs in the DJ's queue instead of singing them in turn with the speech "
                                  "(needs the DJ's ffmpeg)",
                        variable=self.via_dj_var, command=lambda: s.set('sing_via_dj', self.via_dj_var.get())).pack(
            side=tk.LEFT)
        row = self._row(box)
        ttk.Label(row, text="CPU cores for rendering (0 = half of this PC's)").pack(side=tk.LEFT)
        self.workers_var = tk.StringVar(value=str(s.get('workers')))
        self._spin(row, self.workers_var, 0, 32, 1, lambda: self._save_int('workers', self.workers_var))
        ttk.Label(row, text=f"(this PC has {os.cpu_count()}; renders run at low priority)",
                  style='Hint.TLabel').pack(side=tk.LEFT, padx=6)

    def _spin(self, parent, var, low, high, step, save):
        box = ttk.Spinbox(parent, from_=low, to=high, increment=step, width=6, textvariable=var, command=save)
        box.pack(side=tk.LEFT, padx=4)
        box.bind('<FocusOut>', lambda ev: save())
        return box

    def _save_int(self, key, var):
        try:
            self.studio.set(key, int(float(var.get())))
        except ValueError:
            var.set(str(self.studio.get(key)))

    def _save_cmd(self):
        cmd = self.sing_cmd_var.get().strip()
        if not re.fullmatch(r'!?[A-Za-z0-9_]{1,15}', cmd):
            self.sing_cmd_var.set(self.studio.get('sing_command'))
            return
        self.studio.set('sing_command', cmd)

    # -------------------------------------------------------------- results
    def _done(self, tab, result, label):
        self.results[tab] = result
        info = result['info']
        label.config(text=f"{result.get('report', '')} - {info['seconds']:.0f} s of song in {info['took']:.0f} s")
        self.studio.listen(result['wav'])

    def _result(self, tab):
        r = self.results.get(tab)
        if not r:
            self.status_var.set("Make one first")
        return r

    def listen(self, tab):
        r = self._result(tab)
        if r:
            self.studio.listen(r['wav'])

    def play_in_game(self, tab):
        r = self._result(tab)
        if r:
            where = self.studio.play_in_game(r['wav'], r['title'])
            self.status_var.set({'dj': "Playing through the DJ", 'queue': "In game: it plays in turn with the speech"}.get(
                where, "Playing in game"))

    def save(self, tab):
        r = self._result(tab)
        if not r:
            return
        from tkinter import simpledialog
        title = simpledialog.askstring("Save to Songs", "Name:", initialvalue=r['title'], parent=self.win)
        if title and title.strip():
            path = self.studio.save_song(r['song'], r['wav'], title.strip())
            self.status_var.set(f"Saved as {path.name}")
            self.refresh_songs()

    # -------------------------------------------------------------- jobs
    def run_job(self, label, fn, then=None):
        if self.job and not self.job['done']:
            self.status_var.set("Busy - wait for it or press Cancel")
            return
        job = {'stop': threading.Event(), 'progress': 0.0, 'text': f"{label}...", 'done': False, 'result': None,
               'error': None, 'then': then}

        def progress(done, total, text):
            job['progress'] = done / max(1, total)
            job['text'] = text

        def runner():
            try:
                job['result'] = fn(progress, job['stop'].is_set)
            except engine.Stopped:
                job['error'] = "Cancelled"
            except Exception as e:
                logger.error(f"Chimera studio: {label} failed: {e}")
                job['error'] = str(e)
            job['done'] = True
        self.job = job
        self.cancel_btn.config(state=tk.NORMAL)
        threading.Thread(target=runner, daemon=True).start()

    def cancel(self):
        if self.job and not self.job['done']:
            self.job['stop'].set()
            self.status_var.set("Cancelling...")

    def _poll(self):
        job = self.job
        if job:
            self.progress['value'] = job['progress']
            if not job['done']:
                self.status_var.set(job['text'])
            elif not job.get('reported'):
                job['reported'] = True
                self.cancel_btn.config(state=tk.DISABLED)
                self.progress['value'] = 0
                if job['error']:
                    self.status_var.set(job['error'][:200])
                else:
                    self.status_var.set("Done")
                    if job['then']:
                        try:
                            job['then'](job['result'])
                        except Exception as e:
                            self.status_var.set(str(e))
        self._poll_job = self.win.after(150, self._poll)

    def lift(self):
        self.win.deiconify()
        self.win.lift()
        self.win.focus_force()

    def close(self):
        if self._poll_job:
            self.win.after_cancel(self._poll_job)
            self._poll_job = None
        if self.job and not self.job['done']:
            self.job['stop'].set()
        self.win.destroy()
        if self._on_close:
            self._on_close()


def make_instrumental(notes, inst_name, band, bpm, fx='None'):
    """A song of an instrument playing `notes` (written in the female register; moved into the instrument's range)
    with a band following the chords worked out from the melody"""
    inst = engine.INSTRUMENTS[inst_name]
    chords = tunes.auto_chords(notes, 4)
    lead_in = 4 if band != 'A cappella' else 0
    lead_notes = ([[0, lead_in]] if lead_in else []) + [list(n) for n in notes]
    plan = ([(chords[0][0], lead_in)] if lead_in else []) + chords
    lead = engine.instrument_part('lead', inst, lead_notes, bpm, fx=engine.FX_PRESETS.get(fx) or None)
    parts = [lead]
    band_list, levels = engine.band_parts(band, plan, bpm)
    parts += band_list
    song = {'title': f"{inst_name} tune", 'bpm': bpm, 'beats': 4, 'reverb': 0.16, 'parts': parts}
    if levels:
        song['levels'] = {k: v + 4 for k, v in levels.items()}       # an instrument lead: the band sits a bit higher
    pattern = engine.BAND_BEATS.get(band)
    if pattern:
        song['beat'] = [{'from': 0, 'to': sum(n[1] for n in lead_notes), 'pattern': pattern}]
        song['beat_gain'] = 0.45
    return song
