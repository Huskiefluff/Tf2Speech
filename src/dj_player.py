"""
DJ player for the TTS: plays local music and YouTube audio into the same output as the TTS (VoiceMeeter),
with a queue, ducking under TTS speech, loudness levelling, "now playing" announcements and chat song requests.

Audio path: ffmpeg decodes anything (mp3/flac/m4a/ogg/wav, or a YouTube audio stream found by yt-dlp) to raw
48 kHz stereo PCM on a pipe -> volume and ducking are applied here -> PyAudio plays it on the output device.
Nothing is written to disk while playing (no temp files); yt-dlp runs with --no-cache-dir.

DJEngine runs the player in its own thread and never touches Tk. DJWindow is the Tk window; it only reads the
engine's state on a timer (every 250 ms), so no Tk calls ever come from a background thread.
"""

import array
import hashlib
import json
import logging
import os
import random
import re
import secrets
import shutil
import ssl
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from collections import deque
from pathlib import Path

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
try:
    import ui_theme  # sizes that follow Windows scaling, theme hint colour
except Exception:
    ui_theme = None

try:
    import numpy as np
except ImportError:  # slower pure-Python volume fallback below
    np = None

try:
    import pyaudio
except ImportError:
    pyaudio = None

try:
    from dectalk_native import find_output_device
except Exception:  # same matching rules, kept here so the DJ still works if DECtalk can't load
    def find_output_device(pa, device_name):
        if not device_name or device_name.strip().lower() == 'default':
            return None, None
        wanted = device_name.lower().replace('(recommended)', '').strip()
        outputs = [(i, pa.get_device_info_by_index(i)['name']) for i in range(pa.get_device_count())
                   if pa.get_device_info_by_index(i).get('maxOutputChannels', 0) > 0]
        for i, name in outputs:
            if name.lower().strip() == wanted:
                return i, name
        for i, name in outputs:
            if wanted in name.lower():
                return i, name
        for i, name in outputs:
            if len(name) >= 12 and wanted.startswith(name.lower().strip()):
                return i, name
        return None, None

logger = logging.getLogger(__name__)

RATE = 48000
CHANNELS = 2
FRAMES_PER_CHUNK = 2048                       # ~43 ms of audio per write
CHUNK_BYTES = FRAMES_PER_CHUNK * CHANNELS * 2  # 16-bit samples
NO_WINDOW = subprocess.CREATE_NO_WINDOW if sys.platform == 'win32' else 0
# yt-dlp and ffmpeg run below normal priority, so the game always goes first (a song start can use a full core)
LOW_PRIORITY = NO_WINDOW | getattr(subprocess, 'BELOW_NORMAL_PRIORITY_CLASS', 0)
AUDIO_EXTENSIONS = {'.mp3', '.flac', '.m4a', '.aac', '.ogg', '.opus', '.wav', '.wma', '.webm', '.mp4', '.mka', '.aiff'}
# Chat requests may only be YouTube links (or search words). Any other link would make this PC fetch a page a
# stranger chose - an easy way for someone to grab your IP address.
YOUTUBE_URL = re.compile(r'^https?://(?:www\.|m\.|music\.)?(?:youtube\.com/(?:watch\?|shorts/|live/)|youtu\.be/)\S+$', re.I)
YTDLP_DOWNLOAD_URL = "https://github.com/yt-dlp/yt-dlp/releases/latest/download/yt-dlp.exe"
# ffmpeg, LGPL build from BtbN (the Windows builds linked from ffmpeg.org). The "shared" build is an ~80 MB
# download; ffmpeg.exe + ffprobe.exe + their DLLs (~160 MB) are unpacked into an "ffmpeg" folder next to the
# TTS, nothing is installed, and the zip is deleted afterwards.
FFMPEG_DOWNLOAD_URL = "https://github.com/BtbN/FFmpeg-Builds/releases/download/latest/ffmpeg-master-latest-win64-lgpl-shared.zip"
FFMPEG_MISSING = "ffmpeg isn't installed yet - click Download ffmpeg in the DJ window (one-time, about 80 MB)"

DEFAULTS = {
    'volume': 40,                 # %
    'duck_enabled': True,
    'duck_level': 25,             # % of the music volume while the TTS talks
    'normalize': True,            # even out loudness between songs (ffmpeg dynaudnorm)
    'announce': False,            # "Now playing ..." through the TTS
    'announce_voice': 'Default',  # 'Default' = the announcement voice from the Announcements tab
    'requests': 'off',            # chat !sr: 'off' | 'admins' | 'everyone'
    'request_max_minutes': 8,     # 0 = no limit (admins are never limited)
    'request_limit': 1,           # songs one non-admin may have waiting (queue + awaiting approval); 0 = no limit
    'autoplay': True,             # start playing when something is added to an empty, stopped queue
    'shuffle': False,
    'repeat': 'off',              # 'off' | 'all' | 'one'
    'output_device': '',          # '' = same device as the TTS
    'bass_db': 0,                 # bass boost/cut in dB (TF2's voice codec is boomy; around -6 helps)
    'request_source': 'youtube',  # what !sr words search: 'youtube' | 'library' | 'library_first'
    'request_approval': False,    # requests wait in the Requests tab until the DJ approves them
    'approval_admins_skip': True, # ...except admins' requests
    'scrobble': False,            # tell the Subsonic server what was played (play counts)
    'vote_skip': False,           # chat !skip: enough different players' votes skip the current song
    'vote_skip_votes': 3,         # ...how many different players (an admin's !skip always skips at once)
    'vote_skip_requester': True,  # the player who requested the song can skip it alone
}

# Age-restricted videos only play for a signed-in YouTube account; the DJ deliberately never uses anyone's login,
# so they're skipped (and chat requests for them are denied)
AGE_RESTRICTED = re.compile(r'confirm your age|age.restricted|inappropriate for some users', re.I)

# yt-dlp's errors, said so the DJ knows what's going on
FRIENDLY_ERRORS = [
    (AGE_RESTRICTED, "age-restricted, skipped"),
]


def friendly_error(text):
    for pattern, message in FRIENDLY_ERRORS:
        if pattern.search(text or ''):
            return message
    return text


# Status messages that report a problem: these also go to tts_tf2.log (see DJEngine.status)
PROBLEM = re.compile(r"fail|couldn.t|can.t|error|not found|missing|isn.t installed|stopped after|took too long|"
                     r"no audio files|is empty|library: ", re.I)
NOT_A_PROBLEM = ("Added ", "Approved ", "Denied ", "Loading ", "Searching ", "Looking up", "Connected to ")


def scrub(text):
    """yt-dlp / ffmpeg output for the log without what names the song: links and YouTube video ids"""
    text = re.sub(r'https?://\S+', '(link)', text or '')
    return re.sub(r'(\[[\w:+-]+\]) [\w-]{11}:', r'\1', text)


def fmt_time(seconds):
    """1:05, 12:34, 1:02:03 - or ? when unknown"""
    if seconds is None:
        return '?'
    seconds = int(max(0, seconds))
    h, rest = divmod(seconds, 3600)
    m, s = divmod(rest, 60)
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m}:{s:02d}"


def clean_title(title):
    """Drop the usual YouTube clutter so "now playing" reads well: (Official Video), [4K], | Lyrics ..."""
    junk = r'official|video|audio|lyrics?|visuali[sz]er|hd|hq|4k|1080p|remaster(?:ed)?|mv|music video|explicit'
    title = re.sub(r'\s*[\(\[][^\)\]]*\b(?:' + junk + r')\b[^\)\]]*[\)\]]', '', title, flags=re.I)
    title = re.sub(r'\s*\|.*$', '', title)
    return re.sub(r'\s{2,}', ' ', title).strip() or title


def make_track(title, source, target, duration=None, requested_by=None):
    return {'title': title, 'source': source, 'target': target,
            'duration': duration, 'requested_by': requested_by}


class SubsonicClient:
    """Minimal Subsonic API client - Navidrome, Airsonic, Gonic etc. all speak it.
    Uses token sign-in, so the password itself is never stored: only md5(password + salt) and the salt.
    Library tracks are saved in the queue as their song id ('subsonic' source); the stream link (which
    carries the token) is only built at play time and never logged."""
    API_VERSION = '1.16.1'

    def __init__(self, url, user, token, salt, insecure=False):
        self.url = self.normalize_url(url)
        self.user = user
        self.token = token
        self.salt = salt
        self.insecure = insecure  # accept a self-signed HTTPS certificate

    @staticmethod
    def normalize_url(url):
        url = (url or '').strip().rstrip('/')
        if url.lower().endswith('/rest'):
            url = url[:-5]
        if url and not re.match(r'^https?://', url, re.I):
            url = 'http://' + url
        return url

    @staticmethod
    def make_token(password):
        salt = secrets.token_hex(8)
        return hashlib.md5((password + salt).encode('utf-8')).hexdigest(), salt

    def url_for(self, method, **extra):
        params = {'u': self.user, 't': self.token, 's': self.salt, 'v': self.API_VERSION, 'c': 'TF2Speech', 'f': 'json'}
        params.update({k: v for k, v in extra.items() if v is not None})
        return f"{self.url}/rest/{method}.view?" + urllib.parse.urlencode(params)

    def call(self, method, timeout=15, **extra):
        context = ssl._create_unverified_context() if self.insecure else None
        try:
            with urllib.request.urlopen(self.url_for(method, **extra), timeout=timeout, context=context) as r:
                data = json.loads(r.read().decode('utf-8'))
        except urllib.error.HTTPError as e:
            raise RuntimeError(f"server answered {e.code}") from None
        except urllib.error.URLError as e:
            raise RuntimeError(f"can't reach the server ({e.reason})") from None
        response = data.get('subsonic-response', {})
        if response.get('status') != 'ok':
            raise RuntimeError((response.get('error') or {}).get('message') or "the server refused")
        return response

    @staticmethod
    def to_track(song):
        title = song.get('title') or 'Unknown'
        track = make_track(f"{song['artist']} - {title}" if song.get('artist') else title,
                           'subsonic', str(song['id']), song.get('duration'))
        track['album'] = song.get('album') or ''
        return track

    def ping(self):
        self.call('ping')

    def search(self, query, count=40):
        found = self.call('search3', query=query, songCount=count, artistCount=0, albumCount=0)
        return [self.to_track(s) for s in (found.get('searchResult3') or {}).get('song', [])]

    def playlists(self):
        return (self.call('getPlaylists').get('playlists') or {}).get('playlist', [])

    def playlist_tracks(self, playlist_id):
        return [self.to_track(s) for s in (self.call('getPlaylist', id=playlist_id).get('playlist') or {}).get('entry', [])]

    def random_tracks(self, count=20):
        return [self.to_track(s) for s in (self.call('getRandomSongs', size=count).get('randomSongs') or {}).get('song', [])]

    def stream_url(self, song_id):
        return self.url_for('stream', id=song_id, format='raw')  # original file, ffmpeg decodes it

    def scrobble(self, song_id):
        self.call('scrobble', id=song_id, submission='true')


class DJEngine:
    """Queue + player. All public methods are safe to call from any thread."""

    def __init__(self, settings, save_config, tts_active=None, announce=None, tts_device=None, app_dir=None):
        """
        settings:     the config['dj'] dict (read/written in place; save_config() writes the whole config)
        tts_active:   () -> bool, True while the TTS is speaking (for ducking)
        announce:     (text, track) -> None, speaks "now playing" through the TTS
        tts_device:   () -> str, the TTS's output device name (used when 'output_device' is '')
        app_dir:      folder where yt-dlp.exe is kept (next to the TTS exe)
        """
        self.settings = settings
        for removed in ('youtube_signin', 'youtube_cookies_file'):  # the YouTube sign-in option was taken out
            settings.pop(removed, None)
        self._save_config = save_config
        self._tts_active = tts_active or (lambda: False)
        self._announce = announce or (lambda text, track: None)
        self._tts_device = tts_device or (lambda: 'Default')
        self.app_dir = Path(app_dir) if app_dir else Path.cwd()

        self._lock = threading.RLock()
        self.queue = [dict(make_track(**{k: t.get(k) for k in ('title', 'source', 'target', 'duration', 'requested_by')}))
                      for t in settings.get('queue', []) if isinstance(t, dict) and t.get('target')]
        self.history = []          # tracks finished this session, newest last (for Previous)
        self.current = None
        self.state = 'stopped'     # stopped | loading | playing | paused
        self.position = 0.0
        self.status = ''           # last message for the window
        self.queue_version = 0     # bumps whenever the queue changes so the window redraws it
        self.search_results = []
        self.search_version = 0
        self.search_busy = False
        self.ytdlp_busy = False
        self.ffmpeg_busy = False
        # Song requests waiting for the DJ's OK (not saved - they go away when the TTS closes)
        self.pending = []
        self.pending_version = 0
        # Subsonic / Navidrome library
        self.subsonic = None
        self.library_results = []
        self.library_playlists = []    # [(id, name, song count)]
        self.library_version = 0
        self.library_busy = False
        self._load_subsonic()

        self._play_next_track = None   # "Play Now" bypasses shuffle
        self._skip_votes = None        # (the track being voted on, {player names}) - for chat !skip
        self._new_track = False        # announce "now playing" once per track, not after seeks
        self._command = None           # skip | stop | seek | prev | shutdown, picked up by the player thread
        self._seek_to = 0.0
        self._gain = 0.0
        self._proc = None              # running ffmpeg or yt-dlp, killed to interrupt a blocking read
        self._pa = None
        self._wake = threading.Event()
        self._remove_partial_downloads()
        self._thread = threading.Thread(target=self._player_loop, daemon=True, name='DJ player')
        self._thread.start()

    def _remove_partial_downloads(self):
        """Leftovers from a download that was cut off (TTS closed or crashed mid-download)"""
        for name in ('ffmpeg-download.zip', 'yt-dlp.exe.part'):
            try:
                (self.app_dir / name).unlink()
            except OSError:
                pass
        for name in ('ffmpeg.new', 'ffmpeg.old'):
            if (self.app_dir / name).exists():
                if name == 'ffmpeg.old' and not (self.app_dir / 'ffmpeg').exists():
                    try:
                        os.replace(self.app_dir / name, self.app_dir / 'ffmpeg')  # the swap was interrupted
                        continue
                    except OSError:
                        pass
                shutil.rmtree(self.app_dir / name, ignore_errors=True)

    # ------------------------------------------------------------------ settings
    def get(self, key):
        return self.settings.get(key, DEFAULTS.get(key))

    def set(self, key, value):
        self.settings[key] = value
        self._save()

    def _save(self):
        try:
            self._save_config()
        except Exception as e:
            logger.error(f"DJ: could not save settings: {e}")

    def _queue_changed(self, save=True):
        self.queue_version += 1
        if save:
            # keys starting with _ are per-session (e.g. a cached YouTube stream link) and aren't saved
            self.settings['queue'] = [{k: v for k, v in t.items() if not k.startswith('_')} for t in self.queue[:1000]]
            self._save()

    # ------------------------------------------------------------------ tools
    def ffmpeg_path(self):
        return self._tool('ffmpeg')

    def ffprobe_path(self):
        ffmpeg = self.ffmpeg_path()
        if ffmpeg:
            sibling = Path(ffmpeg).with_name('ffprobe.exe' if sys.platform == 'win32' else 'ffprobe')
            if sibling.is_file():
                return str(sibling)
        return self._tool('ffprobe')

    def ytdlp_path(self):
        return self._tool('yt-dlp')

    def _tool(self, name):
        """Configured path, then next to the TTS exe (or in its ffmpeg folder), then PATH"""
        custom = self.settings.get(f"{name.replace('-', '')}_path")
        exe = f"{name}.exe" if sys.platform == 'win32' else name
        for candidate in (custom, str(self.app_dir / exe), str(self.app_dir / 'ffmpeg' / exe)):
            if candidate and os.path.isfile(candidate):
                return candidate
        return shutil.which(name)

    def update_ffmpeg(self):
        """Download ffmpeg (LGPL build) into the "ffmpeg" folder next to the TTS - or replace it with the latest.
        Runs in the background; progress shows in self.status. Leaves nothing behind but that folder."""
        if self.ffmpeg_busy:
            return
        if self.state != 'stopped':
            self.status = "Stop the music first, then download/update ffmpeg"
            return

        def work():
            self.ffmpeg_busy = True
            zip_path = self.app_dir / 'ffmpeg-download.zip'
            staging = self.app_dir / 'ffmpeg.new'
            target = self.app_dir / 'ffmpeg'
            old = self.app_dir / 'ffmpeg.old'
            try:
                self.status = "Downloading ffmpeg..."
                with urllib.request.urlopen(FFMPEG_DOWNLOAD_URL, timeout=60) as response, open(zip_path, 'wb') as f:
                    total = int(response.headers.get('Content-Length') or 0)
                    done = 0
                    while True:
                        block = response.read(1 << 20)
                        if not block:
                            break
                        f.write(block)
                        done += len(block)
                        self.status = (f"Downloading ffmpeg... {done / 1e6:.0f} of {total / 1e6:.0f} MB" if total
                                       else f"Downloading ffmpeg... {done / 1e6:.0f} MB")
                self.status = "Unpacking ffmpeg..."
                shutil.rmtree(staging, ignore_errors=True)
                staging.mkdir(parents=True)
                with zipfile.ZipFile(zip_path) as z:
                    for info in z.infolist():
                        name = info.filename.rsplit('/', 1)[-1]
                        wanted = ('/bin/' in info.filename and (name.lower().endswith('.dll')
                                                                 or name.lower() in ('ffmpeg.exe', 'ffprobe.exe'))) \
                            or name.upper() == 'LICENSE.TXT'
                        if wanted and not info.is_dir():
                            with z.open(info) as src, open(staging / name, 'wb') as dst:
                                shutil.copyfileobj(src, dst)
                if not (staging / 'ffmpeg.exe').is_file():
                    raise RuntimeError("the download didn't contain ffmpeg.exe")
                subprocess.run([str(staging / 'ffmpeg.exe'), '-hide_banner', '-version'], capture_output=True,
                               timeout=30, check=True, creationflags=NO_WINDOW, stdin=subprocess.DEVNULL)
                shutil.rmtree(old, ignore_errors=True)
                if target.exists():
                    os.replace(target, old)  # fails if a sound is playing from it right now
                os.replace(staging, target)
                shutil.rmtree(old, ignore_errors=True)
                self.status = f"ffmpeg is ready ({target})"
            except Exception as e:
                self.status = f"ffmpeg download failed: {e}"
                if old.exists() and not target.exists():
                    try:
                        os.replace(old, target)  # put the previous copy back
                    except OSError:
                        pass
            finally:
                try:
                    zip_path.unlink()
                except OSError:
                    pass
                shutil.rmtree(staging, ignore_errors=True)
                self.ffmpeg_busy = False
        threading.Thread(target=work, daemon=True).start()

    # ------------------------------------------------------------------ queue editing
    def add_tracks(self, tracks, front=False):
        with self._lock:
            was_empty = not self.queue and self.current is None and not self._play_next_track
            if front:
                self.queue[0:0] = tracks
            else:
                self.queue.extend(tracks)
            self._queue_changed()
        # Auto-play: nothing was queued and nothing playing, so start. (If you pressed Stop with songs still
        # queued, the queue isn't empty and adding more won't start it.)
        if tracks and was_empty and self.state == 'stopped' and self.get('autoplay'):
            self.play()

    def add_files(self, paths):
        """Add audio files now (named from the file); lengths and tags are filled in by a background probe"""
        tracks = [make_track(Path(p).stem, 'file', str(p)) for p in paths
                  if Path(p).suffix.lower() in AUDIO_EXTENSIONS]
        if not tracks:
            self.status = "No audio files there"
            return 0
        self.add_tracks(tracks)
        threading.Thread(target=self._probe_files, args=(tracks,), daemon=True).start()
        self.status = f"Added {len(tracks)} file(s)"
        return len(tracks)

    def add_folder(self, folder):
        files = sorted((str(p) for p in Path(folder).rglob('*') if p.suffix.lower() in AUDIO_EXTENSIONS),
                       key=str.lower)
        return self.add_files(files)

    def _probe_files(self, tracks):
        ffprobe = self.ffprobe_path()
        if not ffprobe:
            return
        for track in tracks:
            try:
                out = subprocess.run(
                    [ffprobe, '-v', 'error', '-show_entries', 'format=duration:format_tags=title,artist',
                     '-of', 'default=noprint_wrappers=1', track['target']],
                    capture_output=True, timeout=15, creationflags=NO_WINDOW, stdin=subprocess.DEVNULL)
                fields = {}
                for line in out.stdout.decode('utf-8', 'replace').splitlines():
                    key, _, value = line.partition('=')
                    fields[key.strip().lower().replace('tag:', '')] = value.strip()
                if fields.get('duration', 'N/A') not in ('N/A', ''):
                    track['duration'] = float(fields['duration'])
                if fields.get('title'):
                    track['title'] = f"{fields['artist']} - {fields['title']}" if fields.get('artist') else fields['title']
            except Exception as e:
                logger.debug(f"DJ: probe failed for {track['target']}: {e}")
            self.queue_version += 1  # redraw as lengths come in
        with self._lock:
            self._queue_changed()

    def remove(self, indices):
        with self._lock:
            for i in sorted(set(indices), reverse=True):
                if 0 <= i < len(self.queue):
                    del self.queue[i]
            self._queue_changed()

    def move(self, index, delta):
        with self._lock:
            new = index + delta
            if 0 <= index < len(self.queue) and 0 <= new < len(self.queue):
                self.queue[index], self.queue[new] = self.queue[new], self.queue[index]
                self._queue_changed()
                return new
        return index

    def clear(self):
        with self._lock:
            self.queue.clear()
            self._queue_changed()

    def play_now(self, index):
        with self._lock:
            if not (0 <= index < len(self.queue)):
                return
            self._play_next_track = self.queue.pop(index)
            self._queue_changed()
            if self.state == 'stopped':
                self.play()
            else:
                self._send('skip')

    # ------------------------------------------------------------------ transport
    def play(self):
        with self._lock:
            if self.state == 'paused':
                self.state = 'playing'
                return
            if self.state != 'stopped':
                return
            if not (self.queue or self.current or self._play_next_track):
                self.status = "The queue is empty - add some music first"
                return
            self.state = 'loading'
            self._command = None
            self._wake.set()

    def pause(self):
        with self._lock:
            if self.state in ('playing', 'loading'):
                self.state = 'paused'

    def toggle(self):
        if self.state in ('stopped', 'paused'):
            self.play()
        else:
            self.pause()

    def skip(self):
        if self.state != 'stopped':
            self._send('skip')

    def stop(self):
        if self.state != 'stopped':
            self._send('stop')

    def votes_needed(self):
        try:
            return max(1, min(20, int(self.get('vote_skip_votes'))))
        except (TypeError, ValueError):
            return DEFAULTS['vote_skip_votes']

    def vote_skip(self, username, is_admin):
        """Chat '!skip'. Returns (outcome, votes, needed):
        'skipped'  the song is skipped - an admin, the player who requested it, or the last vote needed
        'counted'  a new vote, not enough yet
        'again'    this player already voted for this song
        'off'      vote skipping is switched off (and the player isn't an admin)
        'nothing'  no song is playing
        Votes belong to one song: they start over when the next one plays."""
        needed = self.votes_needed()
        with self._lock:
            track = self.current
            if self.state == 'stopped' or track is None:
                return 'nothing', 0, needed
            if not is_admin and not self.get('vote_skip'):
                return 'off', 0, needed
            if self._skip_votes is None or self._skip_votes[0] is not track:
                self._skip_votes = (track, set())
            voters = self._skip_votes[1]
            requester = (track.get('requested_by') or '').lower()
            alone = is_admin or (self.get('vote_skip_requester') and requester and requester == username.lower())
            if not alone:
                if username.lower() in voters:
                    return 'again', len(voters), needed
                voters.add(username.lower())
                if len(voters) < needed:
                    logger.info(f"DJ: skip vote {len(voters)} of {needed}")
                    return 'counted', len(voters), needed
            votes = len(voters)
            self._skip_votes = None
        why = "an admin" if is_admin else ("the player who requested it" if alone else f"{votes} votes")
        logger.info(f"DJ: song skipped from chat ({why})")
        self.status = f"Skipped from chat ({why})"
        self.skip()
        return 'skipped', votes, needed

    def seek(self, seconds):
        if self.state != 'stopped' and self.current:
            self._seek_to = max(0.0, float(seconds))
            self._send('seek')

    def previous(self):
        """Back to the start of this song, or (in the first 3 seconds) the song before it"""
        if self.state == 'stopped':
            return
        if self.position > 3 or not self.history:
            self.seek(0)
        else:
            self._send('prev')

    def _send(self, command):
        self._command = command
        self._kill_proc()   # unblocks a read/resolve so the player thread sees the command right away
        self._wake.set()

    def _kill_proc(self):
        proc = self._proc
        if proc and proc.poll() is None:
            try:
                proc.kill()
            except Exception:
                pass

    def shutdown(self):
        self._send('shutdown')
        self._thread.join(timeout=3)
        with self._lock:
            # whatever was playing goes back to the front of the saved queue for next time
            if self.current:
                self.queue.insert(0, self.current)
                self.current = None
            self._queue_changed()
        if self._pa:
            try:
                self._pa.terminate()
            except Exception:
                pass

    # ------------------------------------------------------------------ player thread
    def _take_next(self):
        if self._play_next_track:
            track, self._play_next_track = self._play_next_track, None
            return track
        if not self.queue:
            return None
        index = random.randrange(len(self.queue)) if self.get('shuffle') else 0
        track = self.queue.pop(index)
        self._queue_changed()
        return track

    def _player_loop(self):
        failures = 0
        while True:
            self._wake.wait()
            self._wake.clear()
            while True:
                if self._command == 'shutdown':
                    return
                with self._lock:
                    if self.state == 'stopped':
                        break
                    if self.current is None:
                        self.current = self._take_next()
                        self._new_track = True
                        if self.current is None:
                            self.state, self.position = 'stopped', 0.0
                            self.status = "Queue finished"
                            break
                    track = self.current
                    start, self._seek_to = self._seek_to, 0.0
                    self._command = None
                    if self.state != 'paused':
                        self.state = 'loading'
                # The log follows each song (never its name): what it was, whether sound came, how it ended
                self._status_logged = ''
                began = time.time()
                logger.info(f"DJ: starting a song ({track['source']}"
                            f"{', a chat request' if track.get('requested_by') else ''}"
                            f"{f', from {start:.0f} s' if start else ''}) at volume {self.get('volume')}%")
                try:
                    outcome = self._play_track(track, start)
                except Exception as e:
                    logger.error(f"DJ: playback crashed: {e}", exc_info=True)
                    self.status = f"Playback error: {e}"
                    outcome = 'error'
                length = f" of about {track['duration']:.0f} s" if track.get('duration') else ''
                logger.info(f"DJ: song {outcome} after {time.time() - began:.0f} s, played up to "
                            f"{self.position:.0f} s{length}")
                with self._lock:
                    if outcome == 'shutdown':
                        return
                    if outcome == 'seek':
                        continue  # same song, new start position
                    if outcome == 'stop':
                        self.queue.insert(0, track)  # Play starts it again
                        self.current = None
                        self.state, self.position = 'stopped', 0.0
                        self._queue_changed()
                        break
                    if outcome == 'prev':
                        self.queue.insert(0, track)
                        if self.history:
                            self.queue.insert(0, self.history.pop())
                        self.current = None
                        self._queue_changed()
                        continue
                    failures = failures + 1 if outcome == 'error' else 0
                    if failures >= 3:
                        self.status = "Stopped after 3 songs in a row failed to play - " + self.status
                        self.current = None
                        self.state, self.position = 'stopped', 0.0
                        failures = 0
                        break
                    if outcome == 'ended':
                        self._scrobble(track)  # play count on the music server, if that's switched on
                    if outcome == 'ended' and self.get('repeat') == 'one':
                        continue  # same track again from the top
                    self.history.append(track)
                    del self.history[:-50]
                    if self.get('repeat') == 'all' and outcome in ('ended', 'skip'):
                        self.queue.append(dict(track))
                        self._queue_changed()
                    self.current = None

    _status = ''
    _status_logged = ''

    @property
    def status(self):
        """The last message for the DJ window. One that reports a problem is also written to tts_tf2.log, so a
        log sent with a bug report says why something didn't play, download or connect - until v1.2.1 the reason
        only ever showed in the window. The song's title, file and link are left out: the log names no songs, as
        it holds no chat."""
        return self._status

    @status.setter
    def status(self, text):
        self._status = text
        # "Added <title>" and the like carry a song's name, and a name may hold any word: never a problem report
        if text and PROBLEM.search(text) and not text.startswith(NOT_A_PROBLEM):
            line = self._without_song(text)
            if line != self._status_logged:  # the same message again says nothing new
                self._status_logged = line
                logger.warning(f"DJ: {line}")

    def _without_song(self, text, track=None):
        track = track or self.current
        if track:
            for private, word in ((track.get('target'), 'its file'), (track.get('title'), 'the song')):
                if private:
                    text = text.replace(str(private), word)
        return scrub(text)

    def describe_tools(self):
        """One line for the log about what the DJ needs to play anything: a missing or broken tool is the usual
        reason a song is found but never heard. Runs yt-dlp once (a second or two), so call it off the GUI thread."""
        ffmpeg, ytdlp = self.ffmpeg_path(), self.ytdlp_path()
        version = ''
        if ytdlp:
            try:
                out = subprocess.run([ytdlp, '--version'], capture_output=True, text=True, timeout=30,
                                     stdin=subprocess.DEVNULL, creationflags=LOW_PRIORITY).stdout.strip()
                version = f" (version {out.splitlines()[-1]})" if out else " (gave no version)"
            except Exception as e:
                version = f" (could not run it: {e})"
        runtime = 'Deno' if shutil.which('deno') else 'Node' if shutil.which('node') else 'none found'
        return (f"ffmpeg: {ffmpeg or 'NOT FOUND'} | yt-dlp: {(ytdlp or 'NOT FOUND') + version} | "
                f"JavaScript runtime for YouTube: {runtime} | PyAudio: {'yes' if pyaudio else 'MISSING'} | "
                f"output: {self.get('output_device') or 'same as the TTS'} | volume {self.get('volume')}% | "
                f"chat requests: {self.get('requests')}")

    def _play_track(self, track, start):
        """Play one track from start seconds. Returns ended | skip | stop | seek | prev | shutdown | error."""
        ffmpeg = self.ffmpeg_path()
        if not ffmpeg:
            self.status = FFMPEG_MISSING
            return 'stop'
        if pyaudio is None:
            self.status = "PyAudio is missing, so the DJ can't play audio"
            return 'stop'

        self.position = start
        loading_since = time.time()
        source = track['target']
        feeder = None  # yt-dlp fetching a YouTube song's audio for ffmpeg
        if track['source'] == 'youtube':
            # YouTube refuses its audio links to anything but yt-dlp itself (403 Forbidden for ffmpeg, even with
            # browser headers), so yt-dlp fetches the audio and hands it to ffmpeg through a pipe
            ytdlp = self.ytdlp_path()
            if not ytdlp:
                self.status = "yt-dlp isn't installed - use Download yt-dlp in the DJ window"
                return 'error'
            self.status = f"Loading {track['title']} from YouTube..."
            try:
                feeder = subprocess.Popen(
                    self._ytdlp_base(ytdlp)
                    + ['--no-progress', '-f', 'bestaudio/best', '--no-playlist', '-o', '-', '--', source],
                    stdout=subprocess.PIPE, stderr=subprocess.PIPE, stdin=subprocess.DEVNULL,
                    creationflags=LOW_PRIORITY, env=dict(os.environ, PYTHONIOENCODING='utf-8'))
            except OSError as e:
                self.status = f"couldn't run yt-dlp: {e}"
                return 'error'
            source = 'pipe:0'
        elif track['source'] == 'subsonic':
            if not self.subsonic:
                self.status = f"Can't play {track['title']}: not connected to your music server (DJ > My library)"
                return 'error'
            source = self.subsonic.stream_url(track['target'])
        elif not os.path.isfile(source):
            self.status = f"File not found: {source}"
            return 'error'

        cmd = [ffmpeg, '-hide_banner', '-loglevel', 'error']
        if feeder is None:
            cmd += ['-nostdin']
        if track['source'] == 'subsonic':
            cmd += ['-reconnect', '1', '-reconnect_streamed', '1', '-reconnect_delay_max', '5']
        if start > 0 and feeder is None:
            cmd += ['-ss', f'{start:.2f}']
        cmd += ['-i', source, '-vn', '-sn', '-dn']
        if start > 0 and feeder is not None:
            cmd += ['-ss', f'{start:.2f}']  # a pipe can't jump ahead, so ffmpeg skips to the spot as it reads
        filters = []
        bass = float(self.get('bass_db') or 0)
        if bass:
            filters.append(f'bass=g={bass:g}:f=160:width_type=o:w=1')  # low shelf below ~160 Hz
        if self.get('normalize'):
            filters.append('dynaudnorm=f=200:g=11:p=0.9')
        if filters:
            cmd += ['-af', ','.join(filters)]
        cmd += ['-f', 's16le', '-acodec', 'pcm_s16le', '-ac', str(CHANNELS), '-ar', str(RATE), 'pipe:1']

        errors = deque(maxlen=6)
        feeder_errors = deque(maxlen=6)
        try:
            proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                    stdin=feeder.stdout if feeder else subprocess.DEVNULL, creationflags=LOW_PRIORITY)
        except OSError as e:
            self.status = f"Couldn't start ffmpeg: {e}"
            if feeder:
                feeder.kill()
            return 'stop'
        self._proc = proc
        if feeder:
            feeder.stdout.close()  # ffmpeg has it now; if ffmpeg stops, yt-dlp stops too

        def drain_errors(pipe, lines):  # keep error output from filling its pipe and stalling the program
            for line in pipe:
                lines.append(line.decode('utf-8', 'replace').strip())
        threading.Thread(target=drain_errors, args=(proc.stderr, errors), daemon=True).start()
        if feeder:
            threading.Thread(target=drain_errors, args=(feeder.stderr, feeder_errors), daemon=True).start()

        stream = None
        frames = 0
        try:
            try:
                stream = self._open_stream()
            except Exception as e:
                self.status = f"Couldn't open the audio output: {e}"
                return 'stop'
            self._gain = 0.0  # short fade-in
            while True:
                if self._command:
                    return self._command
                if self.state == 'paused':
                    if stream.is_active():
                        stream.stop_stream()
                    time.sleep(0.05)
                    continue
                if not stream.is_active():
                    stream.start_stream()
                data = proc.stdout.read(CHUNK_BYTES)
                if self._command:
                    return self._command
                if not data:
                    break
                if self.state == 'loading':
                    self.state = 'playing'
                    self.status = ''
                    logger.info(f"DJ: sound started {time.time() - loading_since:.1f} s after loading began")
                if self._new_track:  # first sound of a new song (not after a seek)
                    self._new_track = False
                    self._announce_now_playing(track)
                stream.write(self._apply_gain(data))
                frames += len(data) // (CHANNELS * 2)
                self.position = start + frames / RATE
            proc.wait(timeout=5)
            if frames == 0:
                # Found but never heard: what the two tools said goes in the log (links and video ids taken out)
                logger.warning(f"DJ: no sound came. ffmpeg ended with code {proc.returncode} and said: "
                               f"{self._without_song(' | '.join(errors), track) or 'nothing'}")
                if feeder is not None:
                    try:
                        feeder.wait(timeout=5)
                    except subprocess.TimeoutExpired:
                        pass
                    logger.warning(f"DJ: yt-dlp ended with code {feeder.returncode} and said: "
                                   f"{scrub(' | '.join(feeder_errors)) or 'nothing'}")
                    why = [l for l in feeder_errors if l.startswith('ERROR')]
                    if why or feeder.returncode not in (0, None):
                        reason = friendly_error(why[-1].replace('ERROR: ', '')) if why \
                            else f"yt-dlp exit code {feeder.returncode}"
                        self.status = f"Couldn't play {track['title']}: {reason}"
                        return 'error'
                if proc.returncode not in (0, None):
                    self.status = f"Couldn't play {track['title']}: {errors[-1] if errors else 'ffmpeg error'}"
                    return 'error'
            return 'ended'
        finally:
            self._kill_proc()
            self._proc = None
            if feeder is not None and feeder.poll() is None:
                try:
                    feeder.kill()
                except Exception:
                    pass
            try:
                proc.stdout.close()
            except Exception:
                pass
            if stream is not None:
                try:
                    stream.stop_stream()
                    stream.close()
                except Exception:
                    pass

    def _open_stream(self):
        if self._pa is None:
            self._pa = pyaudio.PyAudio()
        device = self.get('output_device') or self._tts_device()
        index, name = find_output_device(self._pa, device)
        logger.info(f"DJ: playing to {name or 'the default device'}")
        return self._pa.open(format=pyaudio.paInt16, channels=CHANNELS, rate=RATE, output=True,
                             output_device_index=index, frames_per_buffer=FRAMES_PER_CHUNK)

    def _apply_gain(self, data):
        """Music volume x ducking, ramped across the chunk so changes don't click.
        Ducks down in ~0.15 s when the TTS starts talking, comes back up over ~0.6 s."""
        data = data[:len(data) // 4 * 4]
        target = self.get('volume') / 100.0
        if self.get('duck_enabled'):
            try:
                if self._tts_active():
                    target *= self.get('duck_level') / 100.0
            except Exception:
                pass
        chunk_seconds = (len(data) // 4) / RATE
        start = self._gain
        if target < start:
            end = max(target, start - chunk_seconds / 0.15)
        else:
            end = min(target, start + chunk_seconds / 0.6)
        self._gain = end
        if start == end == 1.0:
            return data
        if np is not None:
            samples = np.frombuffer(data, dtype=np.int16).astype(np.float32).reshape(-1, CHANNELS)
            ramp = np.linspace(start, end, len(samples), dtype=np.float32)[:, None]
            return np.clip(samples * ramp, -32768, 32767).astype(np.int16).tobytes()
        samples = array.array('h', data)
        frames = len(samples) // CHANNELS
        for f in range(frames):
            g = start + (end - start) * f / max(1, frames - 1)
            for c in range(CHANNELS):
                i = f * CHANNELS + c
                samples[i] = max(-32768, min(32767, int(samples[i] * g)))
        return samples.tobytes()

    def _announce_now_playing(self, track):
        if not self.get('announce'):
            return
        text = f"Now playing {clean_title(track['title'])}"
        if track.get('requested_by'):
            text += f", requested by {track['requested_by']}"
        # Brackets out: a song title can't smuggle DECtalk commands ([:t 3000,99999]) into the announcement
        text = text.replace('[', ' ').replace(']', ' ').replace('<', ' ').replace('>', ' ')
        try:
            self._announce(text, track)
        except Exception as e:
            logger.error(f"DJ: announce failed: {e}")

    # ------------------------------------------------------------------ YouTube (yt-dlp)
    def _run_ytdlp(self, args, timeout=60, interruptible=False):
        """Run yt-dlp with args; returns (ok, stdout_lines, error_text).
        interruptible: the player thread's lookup - Skip/Stop kill it. (Searches and chat requests run in
        their own threads and must not take over the player's process slot.)"""
        exe = self.ytdlp_path()
        if not exe:
            return False, [], "yt-dlp isn't installed - use Download yt-dlp in the DJ window"
        env = dict(os.environ, PYTHONIOENCODING='utf-8')
        for base in (self._ytdlp_base(exe), self._ytdlp_base(exe, runtime=False)):
            try:
                proc = subprocess.Popen(base + args, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                        stdin=subprocess.DEVNULL, creationflags=LOW_PRIORITY, env=env)
            except OSError as e:
                return False, [], f"couldn't run yt-dlp: {e}"
            if interruptible:
                self._proc = proc
            try:
                out, err = proc.communicate(timeout=timeout)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.communicate()
                return False, [], "yt-dlp took too long"
            finally:
                if interruptible:
                    self._proc = None
            err_text = err.decode('utf-8', 'replace').strip()
            if proc.returncode == 0:
                return True, [l for l in out.decode('utf-8', 'replace').splitlines() if l.strip()], ''
            if '--js-runtimes' in base and 'js-runtimes' in err_text:
                self._old_ytdlp = True  # older yt-dlp without that option: from now on, without it
                continue
            last = err_text.splitlines()[-1] if err_text else f"yt-dlp exit code {proc.returncode}"
            return False, [], friendly_error(last.replace('ERROR: ', ''))
        return False, [], "yt-dlp failed"

    def _ytdlp_base(self, exe, runtime=True):
        """yt-dlp and the options it always gets. YouTube now needs a JavaScript runtime: yt-dlp finds Deno by
        itself, Node has to be named (an old yt-dlp that doesn't know that option gets it left out).
        Never any YouTube login or cookies: the DJ doesn't use anyone's account."""
        base = [exe, '--no-cache-dir', '--no-warnings', '--encoding', 'utf-8']
        if runtime and not getattr(self, '_old_ytdlp', False) and not shutil.which('deno') and shutil.which('node'):
            base += ['--js-runtimes', 'node']
        return base

    def _youtube_info(self, target, stream_url=False):
        """target: a URL or 'ytsearch1:words'. Returns ({title, duration, url, webpage_url, is_live}, error)."""
        args = ['--no-playlist', '--print', 'title', '--print', 'duration', '--print', 'webpage_url',
                '--print', 'is_live']
        if stream_url:
            args = ['-f', 'bestaudio/best'] + args + ['--print', 'urls']
        ok, lines, error = self._run_ytdlp(args + ['--', target], interruptible=stream_url)
        if not ok:
            return None, error
        if len(lines) < 4 + (1 if stream_url else 0):
            return None, "nothing found"
        try:
            duration = float(lines[1])
        except ValueError:
            duration = None
        info = {'title': lines[0], 'duration': duration, 'webpage_url': lines[2], 'is_live': lines[3] == 'True'}
        if stream_url:
            info['url'] = lines[4]
        return info, ''

    def add_youtube(self, text, play_next=False):
        """DJ window box: a link is added directly; anything else is a search (results shown in the window)"""
        text = text.strip()
        if not text:
            return
        if not text.lower().startswith(('http://', 'https://')):
            self.search(text)
            return

        def work():
            self.status = "Looking up the link..."
            info, error = self._youtube_info(text)
            if not info:
                self.status = f"Couldn't add that link: {error}"
                return
            self.add_tracks([make_track(info['title'], 'youtube', info['webpage_url'], info['duration'])],
                            front=play_next)
            self.status = f"Added {info['title']}"
        threading.Thread(target=work, daemon=True).start()

    def search(self, query, count=10):
        def work():
            self.search_busy = True
            self.status = f"Searching YouTube for {query}..."
            ok, lines, error = self._run_ytdlp(['--flat-playlist', '--print', '%(title)s\t%(duration)s\t%(id)s',
                                                '--', f'ytsearch{count}:{query}'])
            results = []
            for line in lines:
                parts = line.split('\t')
                if len(parts) == 3 and parts[2] and parts[2] != 'NA':
                    try:
                        duration = float(parts[1])
                    except ValueError:
                        duration = None
                    results.append(make_track(parts[0], 'youtube', f"https://www.youtube.com/watch?v={parts[2]}", duration))
            self.search_results = results
            self.search_version += 1
            self.search_busy = False
            self.status = f"{len(results)} result(s)" if ok else f"Search failed: {error}"
        threading.Thread(target=work, daemon=True).start()

    def update_ytdlp(self):
        """Download yt-dlp.exe next to the TTS if it's missing, otherwise let it update itself (yt-dlp -U)"""
        if self.ytdlp_busy:
            return

        def work():
            self.ytdlp_busy = True
            try:
                exe = self.ytdlp_path()
                if exe:
                    self.status = "Updating yt-dlp..."
                    proc = subprocess.run([exe, '-U'], capture_output=True, timeout=180,
                                          creationflags=NO_WINDOW, stdin=subprocess.DEVNULL)
                    lines = (proc.stdout + proc.stderr).decode('utf-8', 'replace').strip().splitlines()
                    self.status = f"yt-dlp: {lines[-1] if lines else 'done'}"
                else:
                    target = self.app_dir / 'yt-dlp.exe'
                    partial = target.with_name('yt-dlp.exe.part')
                    self.status = "Downloading yt-dlp (about 18 MB)..."
                    with urllib.request.urlopen(YTDLP_DOWNLOAD_URL, timeout=60) as response, open(partial, 'wb') as f:
                        shutil.copyfileobj(response, f)
                    os.replace(partial, target)
                    self.status = f"yt-dlp downloaded to {target}"
            except Exception as e:
                self.status = f"yt-dlp update failed: {e}"
                try:
                    (self.app_dir / 'yt-dlp.exe.part').unlink()
                except OSError:
                    pass
            finally:
                self.ytdlp_busy = False
        threading.Thread(target=work, daemon=True).start()

    # ------------------------------------------------------------------ Subsonic / Navidrome library
    def _load_subsonic(self):
        saved = self.settings.get('subsonic') or {}
        self.subsonic = (SubsonicClient(saved['url'], saved['user'], saved['token'], saved['salt'], saved.get('insecure', False))
                         if saved.get('token') and saved.get('url') else None)

    def _library_job(self, work, busy_text):
        """Run a library call in the background; errors end up in status"""
        def run():
            self.library_busy = True
            self.status = busy_text
            try:
                work()
            except Exception as e:
                self.status = f"Library: {e}"
            finally:
                self.library_busy = False
                self.library_version += 1
        threading.Thread(target=run, daemon=True).start()

    def subsonic_connect(self, url, user, password, insecure=False):
        """Sign in and remember the server. The password is only used to make the token here."""
        def work():
            token, salt = SubsonicClient.make_token(password)
            client = SubsonicClient(url, user.strip(), token, salt, insecure)
            if not client.url or not client.user:
                raise RuntimeError("fill in the server address and user name")
            client.ping()
            self.subsonic = client
            self.settings['subsonic'] = {'url': client.url, 'user': client.user, 'token': token, 'salt': salt,
                                         'insecure': insecure}
            self._save()
            self.library_playlists = [(str(p['id']), p.get('name', '?'), p.get('songCount', 0)) for p in client.playlists()]
            self.status = f"Connected to {client.url} as {client.user}"
        self._library_job(work, "Connecting to your music server...")

    def subsonic_disconnect(self):
        self.subsonic = None
        self.settings.pop('subsonic', None)
        self._save()
        self.library_results, self.library_playlists = [], []
        self.library_version += 1
        self.status = "Disconnected from the music server"

    def library_refresh_playlists(self):
        if not self.subsonic:
            return
        def work():
            self.library_playlists = [(str(p['id']), p.get('name', '?'), p.get('songCount', 0)) for p in self.subsonic.playlists()]
            self.status = f"{len(self.library_playlists)} playlist(s)"
        self._library_job(work, "Loading playlists...")

    def library_search(self, query):
        if not self.subsonic or not query.strip():
            return
        def work():
            self.library_results = self.subsonic.search(query.strip())
            self.status = f"{len(self.library_results)} song(s) in your library"
        self._library_job(work, f"Searching your library for {query}...")

    def library_add_random(self, count=20):
        if not self.subsonic:
            return
        def work():
            tracks = self.subsonic.random_tracks(count)
            self.add_tracks(tracks)
            self.status = f"Added {len(tracks)} random song(s) from your library"
        self._library_job(work, "Picking random songs...")

    def library_add_playlist(self, playlist_id, name):
        if not self.subsonic:
            return
        def work():
            tracks = self.subsonic.playlist_tracks(playlist_id)
            self.add_tracks(tracks)
            self.status = f"Added {len(tracks)} song(s) from {name}"
        self._library_job(work, f"Loading {name}...")

    def _scrobble(self, track):
        client = self.subsonic
        if client and self.get('scrobble') and track.get('source') == 'subsonic':
            threading.Thread(target=lambda: self._quiet(client.scrobble, track['target']), daemon=True).start()

    @staticmethod
    def _quiet(func, *args):
        try:
            func(*args)
        except Exception as e:
            logger.debug(f"DJ: {e}")

    # ------------------------------------------------------------------ chat song requests
    def request_allowed(self, is_admin):
        mode = self.get('requests')
        return mode == 'everyone' or (mode == 'admins' and is_admin)

    def request(self, username, query, is_admin, reply):
        """Chat '!sr <YouTube link or search words>'. The outcome goes to
        reply(text, outcome, title=None, reason=None) - called from a worker thread - where outcome is
        'accepted' or 'denied', text is for the TTS window and reason is short and speakable ("it's too long").
        Returns False if requests are off for this person, so the caller can ignore the message."""
        if not self.request_allowed(is_admin):
            return False

        def deny(text, reason, detail=''):
            # In the log: who asked and why not - never what they asked for
            logger.info(f"DJ: song request from {username} not taken: {reason}{f' ({scrub(detail)})' if detail else ''}")
            reply(text, 'denied', reason=reason)

        needs_ok = self.get('request_approval') and not (is_admin and self.get('approval_admins_skip'))

        def accept(track, where=''):
            """Queue the pick - or, with approval on, hold it in the Requests tab until the DJ decides"""
            track['requested_by'] = username
            label = f"{track['title']} ({fmt_time(track.get('duration'))}){where}"
            logger.info(f"DJ: song request from {username} taken ({track['source']}, {fmt_time(track.get('duration'))}"
                        f"{', waiting for the DJ to approve' if needs_ok else ''})")
            if needs_ok:
                track['_reply'] = reply  # used when the DJ approves/denies (not saved: starts with _)
                with self._lock:
                    self.pending.append(track)
                    self.pending_version += 1
                reply(f"{username} requested {label} - waiting for your OK (DJ > Requests, or !approve / !deny)",
                      'pending', title=track['title'])
            else:
                self.add_tracks([track])
                reply(f"{username} requested {label}", 'accepted', title=track['title'])

        query = query.strip()
        if not query:
            deny(f"{username}: use !sr with a YouTube link or song name", "say !sr and a song name or YouTube link")
            return True
        if not is_admin:
            waiting = sum(1 for t in self.queue + self.pending if t.get('requested_by') == username)
            limit = int(self.get('request_limit') or 0)
            if limit and waiting >= limit:
                songs = "a song" if limit == 1 else f"{limit} songs"
                deny(f"{username} already has {songs} waiting", f"you already have {songs} waiting")
                return True
        is_link = query.lower().startswith(('http://', 'https://'))
        if is_link:
            if not YOUTUBE_URL.match(query):
                deny(f"{username}: only YouTube links can be requested", "only YouTube links work")
                return True
            target = query
        else:
            target = f'ytsearch1:{query}'
        source = self.get('request_source')
        use_library = not is_link and source in ('library', 'library_first')
        if use_library and not self.subsonic and source == 'library':
            deny(f"{username}: song requests come from the library, but it isn't connected",
                 "the music library isn't connected")
            return True

        def refusal(duration, is_live=False):
            """(chat text, spoken reason) if a non-admin's pick isn't allowed, else None"""
            if is_admin:
                return None
            if is_live or duration is None:
                return f"{username}: live streams can't be requested", "live streams aren't allowed"
            limit = self.get('request_max_minutes')
            if limit and duration > limit * 60:
                return (f"{username}'s request is too long ({fmt_time(duration)}, limit {limit} min)",
                        f"it's too long, the limit is {limit} minutes")
            return None

        def work():
            # Words: the music library first (if set up that way), then YouTube
            if use_library and self.subsonic:
                try:
                    found = self.subsonic.search(query, count=5)
                except Exception as e:
                    found = []
                    logger.warning(f"DJ: library search for a request failed: {e}")
                if found:
                    pick = found[0]
                    refused = refusal(pick.get('duration'))
                    if refused:
                        deny(*refused)
                        return
                    accept(pick, " from the library")
                    return
                if source == 'library':
                    deny(f"Couldn't find {query} in the library for {username}", "that isn't in the library")
                    return
            info, error = self._youtube_info(target)
            if not info and error == friendly_error('age-restricted'):
                deny(f"{username}'s request is age-restricted", "it's age restricted")
                return
            if not info:
                deny(f"Couldn't find a song for {username}" + (f" ({error})" if error else ""), "nothing was found",
                     detail=error)
                return
            refused = refusal(info['duration'], info['is_live'])
            if refused:
                deny(*refused)
                return
            accept(make_track(info['title'], 'youtube', info['webpage_url'], info['duration'], username))
        threading.Thread(target=work, daemon=True).start()
        return True

    def approve_request(self, index=0):
        """DJ said yes: the held request goes into the queue and the player hears it was approved"""
        with self._lock:
            if not (0 <= index < len(self.pending)):
                return None
            track = self.pending.pop(index)
            self.pending_version += 1
        reply = track.pop('_reply', None)
        self.add_tracks([track])
        self.status = f"Approved {track['requested_by']}'s request: {track['title']}"
        if reply:
            reply(f"Approved {track['requested_by']}'s request: {track['title']}", 'approved', title=track['title'])
        return track

    def deny_request(self, index=0, reason="the DJ said no"):
        """DJ said no: the held request is dropped and the player hears why"""
        with self._lock:
            if not (0 <= index < len(self.pending)):
                return None
            track = self.pending.pop(index)
            self.pending_version += 1
        reply = track.pop('_reply', None)
        self.status = f"Denied {track['requested_by']}'s request: {track['title']}"
        if reply:
            reply(f"Denied {track['requested_by']}'s request: {track['title']}", 'dj_denied', reason=reason)
        return track

    # ------------------------------------------------------------------ devices
    @staticmethod
    def list_output_devices():
        """Output device names for the Output picker (MME's 31-character cut-off duplicates removed)"""
        if pyaudio is None:
            return []
        pa = pyaudio.PyAudio()
        try:
            names = []
            for i in range(pa.get_device_count()):
                info = pa.get_device_info_by_index(i)
                if info.get('maxOutputChannels', 0) > 0 and info['name'] not in names:
                    names.append(info['name'])
            return [n for n in names if not any(o != n and o.startswith(n) for o in names)]
        finally:
            pa.terminate()


class DJWindow:
    """The DJ window. Reads the engine's state on a 250 ms timer; never called from other threads."""

    def __init__(self, root, engine, voice_names=None, on_close=None):
        self.engine = engine
        self._voice_names = voice_names or (lambda: ['Default'])
        self._on_close = on_close
        self._queue_seen = -1
        self._search_seen = -1
        self._dragging = False
        self._poll_job = None

        self.win = tk.Toplevel(root)
        self.win.title("DJ")
        if ui_theme:
            ui_theme.size_window(self.win, 960, 760, root, minsize=(760, 640))
        else:
            self.win.geometry("880x760")
            self.win.minsize(760, 640)
        self.win.protocol("WM_DELETE_WINDOW", self.close)

        self._library_seen = -1
        self._build_now_playing()
        self._build_queue()
        self._build_sources()
        self._build_options()
        self.status_var = tk.StringVar()
        ttk.Label(self.win, textvariable=self.status_var, style='Hint.TLabel').pack(fill=tk.X, padx=10, pady=(0, 2))
        ttk.Label(self.win, style='Hint.TLabel', text=(
            "Keys: Space play/pause   Ctrl+Right next   Ctrl+Left previous   Ctrl+S stop   "
            "Del remove   Ctrl+Up/Down move   Ctrl+O add files   Ctrl+F YouTube box")).pack(fill=tk.X, padx=10, pady=(0, 6))
        self._bind_keys()
        self._poll()

    def lift(self):
        self.win.deiconify()
        self.win.lift()
        self.win.focus_force()

    def close(self):
        if self._poll_job:
            self.win.after_cancel(self._poll_job)
        self.win.destroy()
        if self._on_close:
            self._on_close()

    # ------------------------------------------------------------------ layout
    def _build_now_playing(self):
        frame = ttk.LabelFrame(self.win, text="Now playing")
        frame.pack(fill=tk.X, padx=10, pady=(10, 5))
        self.title_var = tk.StringVar(value="Nothing playing")
        ttk.Label(frame, textvariable=self.title_var, font=('Arial', 12, 'bold')).pack(anchor=tk.W, padx=8, pady=(6, 0))
        self.info_var = tk.StringVar()
        ttk.Label(frame, textvariable=self.info_var).pack(anchor=tk.W, padx=8)

        seek_row = ttk.Frame(frame)
        seek_row.pack(fill=tk.X, padx=8, pady=4)
        self.pos_var = tk.DoubleVar(value=0)
        self.seek_scale = ttk.Scale(seek_row, from_=0, to=1, variable=self.pos_var, orient=tk.HORIZONTAL)
        self.seek_scale.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.seek_scale.bind('<ButtonPress-1>', lambda e: setattr(self, '_dragging', True))
        self.seek_scale.bind('<ButtonRelease-1>', self._seek_release)
        self.time_var = tk.StringVar(value="0:00 / 0:00")
        ttk.Label(seek_row, textvariable=self.time_var, width=16, anchor=tk.E).pack(side=tk.LEFT, padx=(8, 0))

        controls = ttk.Frame(frame)
        controls.pack(fill=tk.X, padx=8, pady=(0, 8))
        ttk.Button(controls, text="⏮ Prev", width=8, command=self.engine.previous).pack(side=tk.LEFT, padx=2)
        self.play_btn = ttk.Button(controls, text="▶ Play", width=10, command=self.engine.toggle)
        self.play_btn.pack(side=tk.LEFT, padx=2)
        ttk.Button(controls, text="⏭ Next", width=8, command=self.engine.skip).pack(side=tk.LEFT, padx=2)
        ttk.Button(controls, text="⏹ Stop", width=8, command=self.engine.stop).pack(side=tk.LEFT, padx=2)

        ttk.Label(controls, text="Volume").pack(side=tk.LEFT, padx=(16, 4))
        self.volume_var = tk.IntVar(value=self.engine.get('volume'))
        ttk.Scale(controls, from_=0, to=100, variable=self.volume_var, orient=tk.HORIZONTAL, length=160,
                  command=lambda v: self._set_volume()).pack(side=tk.LEFT)
        self.volume_label = ttk.Label(controls, text=f"{self.volume_var.get()}%", width=5)
        self.volume_label.pack(side=tk.LEFT, padx=4)

        self.shuffle_var = tk.BooleanVar(value=self.engine.get('shuffle'))
        ttk.Checkbutton(controls, text="Shuffle", variable=self.shuffle_var,
                        command=lambda: self.engine.set('shuffle', self.shuffle_var.get())).pack(side=tk.LEFT, padx=(12, 4))
        ttk.Label(controls, text="Repeat").pack(side=tk.LEFT, padx=(8, 2))
        self.repeat_combo = ttk.Combobox(controls, values=["Off", "All", "One"], width=5, state='readonly')
        self.repeat_combo.set(self.engine.get('repeat').capitalize())
        self.repeat_combo.bind('<<ComboboxSelected>>',
                               lambda e: self.engine.set('repeat', self.repeat_combo.get().lower()))
        self.repeat_combo.pack(side=tk.LEFT)

    def _build_queue(self):
        frame = ttk.LabelFrame(self.win, text="Queue")
        frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        tree_frame = ttk.Frame(frame)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=6, pady=(6, 2))
        self.queue_tree = ttk.Treeview(tree_frame, columns=('n', 'title', 'length', 'by'), show='headings',
                                       height=9, selectmode='extended')
        for col, text, width, anchor in (('n', '#', 40, tk.E), ('title', 'Title', 480, tk.W),
                                         ('length', 'Length', 70, tk.E), ('by', 'Requested by', 140, tk.W)):
            self.queue_tree.heading(col, text=text)
            self.queue_tree.column(col, width=width, anchor=anchor, stretch=(col == 'title'))
        scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.queue_tree.yview)
        self.queue_tree.configure(yscrollcommand=scroll.set)
        self.queue_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.queue_tree.bind('<Double-1>', lambda e: self._play_selected())

        buttons = ttk.Frame(frame)
        buttons.pack(fill=tk.X, padx=6, pady=(2, 6))
        ttk.Button(buttons, text="+ Files...", command=self._add_files).pack(side=tk.LEFT, padx=2)
        ttk.Button(buttons, text="+ Folder...", command=self._add_folder).pack(side=tk.LEFT, padx=2)
        ttk.Button(buttons, text="▶ Play Now", command=self._play_selected).pack(side=tk.LEFT, padx=(12, 2))
        ttk.Button(buttons, text="▲", width=3, command=lambda: self._move(-1)).pack(side=tk.LEFT, padx=2)
        ttk.Button(buttons, text="▼", width=3, command=lambda: self._move(1)).pack(side=tk.LEFT, padx=2)
        ttk.Button(buttons, text="✖ Remove", command=self._remove_selected).pack(side=tk.LEFT, padx=2)
        ttk.Button(buttons, text="Clear", command=self._clear).pack(side=tk.LEFT, padx=2)
        self.queue_info_var = tk.StringVar()
        ttk.Label(buttons, textvariable=self.queue_info_var).pack(side=tk.RIGHT, padx=4)

    def _build_sources(self):
        """Where music comes from besides files: YouTube and the Subsonic/Navidrome library, as tabs"""
        notebook = ttk.Notebook(self.win)
        notebook.pack(fill=tk.X, padx=10, pady=5)
        youtube_tab = ttk.Frame(notebook)
        library_tab = ttk.Frame(notebook)
        self.requests_tab = ttk.Frame(notebook)
        notebook.add(youtube_tab, text="YouTube")
        notebook.add(library_tab, text="My library (Subsonic / Navidrome)")
        notebook.add(self.requests_tab, text="Requests")
        self.sources_notebook = notebook
        self._build_youtube(youtube_tab)
        self._build_library(library_tab)
        self._build_requests(self.requests_tab)

    def _build_requests(self, frame):
        """Song requests waiting for the DJ's OK (when 'Requests wait for my OK' is on)"""
        self._pending_seen = -1
        self.pending_tree = ttk.Treeview(frame, columns=('who', 'song', 'length', 'from'), show='headings', height=6)
        for col, text, width in (('who', 'Requested by', 130), ('song', 'Song', 430), ('length', 'Length', 70),
                                 ('from', 'From', 80)):
            self.pending_tree.heading(col, text=text)
            self.pending_tree.column(col, width=width, stretch=(col == 'song'), anchor=tk.E if col == 'length' else tk.W)
        self.pending_tree.pack(fill=tk.X, padx=6, pady=(6, 2))
        self.pending_tree.bind('<Double-1>', lambda ev: self._pending_open())
        row = ttk.Frame(frame)
        row.pack(fill=tk.X, padx=6, pady=(2, 6))
        ttk.Button(row, text="✓ Approve", command=self._pending_approve).pack(side=tk.LEFT, padx=2)
        ttk.Button(row, text="✗ Deny", command=self._pending_deny).pack(side=tk.LEFT, padx=2)
        ttk.Button(row, text="Open link", command=self._pending_open).pack(side=tk.LEFT, padx=(12, 2))
        ttk.Label(row, style='Hint.TLabel', text="In game: !approve / !deny (admins) handle the oldest request").pack(side=tk.LEFT, padx=10)

    def _pending_selected(self):
        sel = self.pending_tree.selection()
        return self.pending_tree.index(sel[0]) if sel else (0 if self.engine.pending else None)

    def _pending_approve(self):
        index = self._pending_selected()
        if index is not None:
            self.engine.approve_request(index)

    def _pending_deny(self):
        index = self._pending_selected()
        if index is not None:
            self.engine.deny_request(index)

    def _pending_open(self):
        """Check a YouTube request in the browser before deciding"""
        index = self._pending_selected()
        if index is None or index >= len(self.engine.pending):
            return
        track = self.engine.pending[index]
        if track.get('source') == 'youtube' and str(track.get('target', '')).startswith('https://'):
            import webbrowser
            webbrowser.open(track['target'])
        else:
            self.engine.status = "That one is from your library - no link to open"

    def _redraw_pending(self):
        e = self.engine
        self._pending_seen = e.pending_version
        self.pending_tree.delete(*self.pending_tree.get_children())
        for track in list(e.pending):
            self.pending_tree.insert('', tk.END, values=(track.get('requested_by') or '', track['title'],
                                                         fmt_time(track.get('duration')),
                                                         {'youtube': 'YouTube', 'subsonic': 'Library'}.get(track['source'], '')))
        count = len(e.pending)
        self.sources_notebook.tab(self.requests_tab, text=f"Requests ({count})" if count else "Requests")

    def _build_library(self, frame):
        e = self.engine
        saved = e.settings.get('subsonic') or {}

        # Sign-in row (shown while not connected)
        self.lib_login = ttk.Frame(frame)
        ttk.Label(self.lib_login, text="Server").pack(side=tk.LEFT)
        self.lib_url = tk.StringVar(value=saved.get('url', 'http://'))
        ttk.Entry(self.lib_login, textvariable=self.lib_url, width=30).pack(side=tk.LEFT, padx=(4, 8))
        ttk.Label(self.lib_login, text="User").pack(side=tk.LEFT)
        self.lib_user = tk.StringVar(value=saved.get('user', ''))
        ttk.Entry(self.lib_login, textvariable=self.lib_user, width=14).pack(side=tk.LEFT, padx=(4, 8))
        ttk.Label(self.lib_login, text="Password").pack(side=tk.LEFT)
        self.lib_pass = tk.StringVar()
        pass_entry = ttk.Entry(self.lib_login, textvariable=self.lib_pass, width=14, show='*')
        pass_entry.pack(side=tk.LEFT, padx=4)
        pass_entry.bind('<Return>', lambda ev: self._lib_connect())
        self.lib_insecure = tk.BooleanVar(value=saved.get('insecure', False))
        ttk.Checkbutton(self.lib_login, text="self-signed HTTPS", variable=self.lib_insecure).pack(side=tk.LEFT, padx=4)
        ttk.Button(self.lib_login, text="Connect", command=self._lib_connect).pack(side=tk.LEFT, padx=4)

        # Connected row
        self.lib_connected = ttk.Frame(frame)
        self.lib_conn_var = tk.StringVar()
        ttk.Label(self.lib_connected, textvariable=self.lib_conn_var).pack(side=tk.LEFT)
        ttk.Button(self.lib_connected, text="Disconnect", command=e.subsonic_disconnect).pack(side=tk.LEFT, padx=8)
        self.lib_hint = ttk.Label(frame, style='Hint.TLabel', text=(
            "Your password isn't saved - only a sign-in token made from it (Subsonic token login)."))

        self.lib_tools = ttk.Frame(frame)
        self.lib_query = tk.StringVar()
        query_entry = ttk.Entry(self.lib_tools, textvariable=self.lib_query, width=30)
        query_entry.pack(side=tk.LEFT)
        query_entry.bind('<Return>', lambda ev: e.library_search(self.lib_query.get()))
        ttk.Button(self.lib_tools, text="Search", command=lambda: e.library_search(self.lib_query.get())).pack(side=tk.LEFT, padx=4)
        ttk.Button(self.lib_tools, text="+ 20 random", command=e.library_add_random).pack(side=tk.LEFT, padx=(8, 4))
        ttk.Label(self.lib_tools, text="Playlist").pack(side=tk.LEFT, padx=(12, 2))
        self.lib_playlist = ttk.Combobox(self.lib_tools, width=28, state='readonly')
        self.lib_playlist.pack(side=tk.LEFT)
        ttk.Button(self.lib_tools, text="+ Add playlist", command=self._lib_add_playlist).pack(side=tk.LEFT, padx=4)
        ttk.Button(self.lib_tools, text="⟳", width=3, command=e.library_refresh_playlists).pack(side=tk.LEFT)

        self.lib_tree = ttk.Treeview(frame, columns=('title', 'album', 'length'), show='headings', height=5,
                                     selectmode='extended')
        for col, text, width in (('title', 'Song', 420), ('album', 'Album', 180), ('length', 'Length', 70)):
            self.lib_tree.heading(col, text=text)
            self.lib_tree.column(col, width=width, stretch=(col != 'length'), anchor=tk.E if col == 'length' else tk.W)
        self.lib_tree.bind('<Double-1>', lambda ev: self._lib_add_selected(front=False))
        self.lib_buttons = ttk.Frame(frame)
        ttk.Button(self.lib_buttons, text="+ Add to Queue", command=lambda: self._lib_add_selected(front=False)).pack(side=tk.LEFT, padx=2)
        ttk.Button(self.lib_buttons, text="Play Next", command=lambda: self._lib_add_selected(front=True)).pack(side=tk.LEFT, padx=2)
        self._lib_layout(connected=None)

    def _lib_layout(self, connected):
        """Swap the sign-in row and the library tools depending on whether we're connected"""
        if connected == getattr(self, '_lib_shown', 'unset'):
            return
        self._lib_shown = connected
        for w in (self.lib_login, self.lib_connected, self.lib_hint, self.lib_tools, self.lib_tree, self.lib_buttons):
            w.pack_forget()
        if connected:
            self.lib_connected.pack(fill=tk.X, padx=6, pady=(6, 2))
            self.lib_tools.pack(fill=tk.X, padx=6, pady=2)
            self.lib_tree.pack(fill=tk.X, padx=6, pady=2)
            self.lib_buttons.pack(fill=tk.X, padx=6, pady=(2, 6))
        else:
            self.lib_login.pack(fill=tk.X, padx=6, pady=(8, 2))
            self.lib_hint.pack(anchor=tk.W, padx=6, pady=(2, 8))

    def _lib_connect(self):
        password = self.lib_pass.get()
        self.lib_pass.set('')  # don't keep it in the window
        self.engine.subsonic_connect(self.lib_url.get(), self.lib_user.get(), password, self.lib_insecure.get())

    def _lib_add_playlist(self):
        index = self.lib_playlist.current()
        if 0 <= index < len(self.engine.library_playlists):
            playlist_id, name, _ = self.engine.library_playlists[index]
            self.engine.library_add_playlist(playlist_id, name)

    def _lib_add_selected(self, front):
        results = self.engine.library_results
        picked = [dict(results[self.lib_tree.index(i)]) for i in self.lib_tree.selection()
                  if self.lib_tree.index(i) < len(results)]
        if picked:
            self.engine.add_tracks(picked, front=front)
            self.engine.status = f"Added {len(picked)} song(s)" + (" to play next" if front else "")

    def _redraw_library(self):
        e = self.engine
        self._library_seen = e.library_version
        self.lib_tree.delete(*self.lib_tree.get_children())
        for track in e.library_results:
            self.lib_tree.insert('', tk.END, values=(track['title'], track.get('album', ''), fmt_time(track.get('duration'))))
        self.lib_playlist['values'] = [f"{name} ({count})" for _, name, count in e.library_playlists]
        if e.library_playlists and self.lib_playlist.current() < 0:
            self.lib_playlist.current(0)

    def _build_youtube(self, frame):
        row = ttk.Frame(frame)
        row.pack(fill=tk.X, padx=6, pady=(6, 2))
        self.yt_var = tk.StringVar()
        self.yt_entry = ttk.Entry(row, textvariable=self.yt_var)
        self.yt_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.yt_entry.bind('<Return>', lambda e: self._youtube_go())
        ttk.Button(row, text="Add link / Search", command=self._youtube_go).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Label(frame, style='Hint.TLabel', text="Paste a YouTube link to add it, or type words to search").pack(anchor=tk.W, padx=6)

        self.results_tree = ttk.Treeview(frame, columns=('title', 'length'), show='headings', height=5)
        self.results_tree.heading('title', text='Search results')
        self.results_tree.heading('length', text='Length')
        self.results_tree.column('title', width=600, stretch=True)
        self.results_tree.column('length', width=70, anchor=tk.E, stretch=False)
        self.results_tree.pack(fill=tk.X, padx=6, pady=2)
        self.results_tree.bind('<Double-1>', lambda e: self._add_results(front=False))

        row2 = ttk.Frame(frame)
        row2.pack(fill=tk.X, padx=6, pady=(2, 6))
        ttk.Button(row2, text="+ Add to Queue", command=lambda: self._add_results(front=False)).pack(side=tk.LEFT, padx=2)
        ttk.Button(row2, text="Play Next", command=lambda: self._add_results(front=True)).pack(side=tk.LEFT, padx=2)
        self.ytdlp_btn = ttk.Button(row2, text="Update yt-dlp", command=self.engine.update_ytdlp)
        self.ytdlp_btn.pack(side=tk.RIGHT, padx=2)
        self.ytdlp_var = tk.StringVar()
        ttk.Label(row2, textvariable=self.ytdlp_var, style='Hint.TLabel').pack(side=tk.RIGHT, padx=6)

    def _build_options(self):
        frame = ttk.LabelFrame(self.win, text="Options")
        frame.pack(fill=tk.X, padx=10, pady=5)
        e = self.engine

        row = ttk.Frame(frame)
        row.pack(fill=tk.X, padx=6, pady=2)
        self.duck_var = tk.BooleanVar(value=e.get('duck_enabled'))
        ttk.Checkbutton(row, text="Lower the music while the TTS talks, to", variable=self.duck_var,
                        command=lambda: e.set('duck_enabled', self.duck_var.get())).pack(side=tk.LEFT)
        self.duck_level_var = tk.StringVar(value=str(e.get('duck_level')))
        duck_box = ttk.Spinbox(row, from_=0, to=100, increment=5, width=5, textvariable=self.duck_level_var,
                               command=self._save_duck_level)
        duck_box.pack(side=tk.LEFT, padx=4)
        duck_box.bind('<FocusOut>', lambda ev: self._save_duck_level())
        ttk.Label(row, text="% of its volume").pack(side=tk.LEFT)

        row = ttk.Frame(frame)
        row.pack(fill=tk.X, padx=6, pady=2)
        self.normalize_var = tk.BooleanVar(value=e.get('normalize'))
        ttk.Checkbutton(row, text="Even out loudness between songs (starts with the next song)",
                        variable=self.normalize_var,
                        command=lambda: e.set('normalize', self.normalize_var.get())).pack(side=tk.LEFT)
        self.autoplay_var = tk.BooleanVar(value=e.get('autoplay'))
        ttk.Checkbutton(row, text="Start playing when something is added to an empty queue",
                        variable=self.autoplay_var,
                        command=lambda: e.set('autoplay', self.autoplay_var.get())).pack(side=tk.LEFT, padx=(16, 0))

        row = ttk.Frame(frame)
        row.pack(fill=tk.X, padx=6, pady=2)
        ttk.Label(row, text="Bass").pack(side=tk.LEFT)
        self.bass_var = tk.DoubleVar(value=float(e.get('bass_db')))
        bass_scale = ttk.Scale(row, from_=-15, to=6, variable=self.bass_var, orient=tk.HORIZONTAL, length=180,
                               command=lambda v: self.bass_label.config(text=f"{round(float(v)):+d} dB"))
        bass_scale.pack(side=tk.LEFT, padx=6)
        bass_scale.bind('<ButtonRelease-1>', lambda ev: self._apply_bass())
        self.bass_label = ttk.Label(row, text=f"{round(self.bass_var.get()):+d} dB", width=7)
        self.bass_label.pack(side=tk.LEFT)
        ttk.Button(row, text="Reset", width=6, command=lambda: (self.bass_var.set(0), self._apply_bass())).pack(side=tk.LEFT)
        ttk.Label(row, text="TF2's voice codec is boomy - try around -6 dB", style='Hint.TLabel').pack(side=tk.LEFT, padx=8)

        row = ttk.Frame(frame)
        row.pack(fill=tk.X, padx=6, pady=2)
        self.announce_var = tk.BooleanVar(value=e.get('announce'))
        ttk.Checkbutton(row, text='Announce "now playing"', variable=self.announce_var,
                        command=lambda: e.set('announce', self.announce_var.get())).pack(side=tk.LEFT)
        ttk.Label(row, text="   DJ voice:").pack(side=tk.LEFT)
        self.announce_voice = ttk.Combobox(row, values=self._voice_names(), width=36, state='readonly')
        self.announce_voice.set(e.get('announce_voice'))
        self.announce_voice.bind('<<ComboboxSelected>>', lambda ev: e.set('announce_voice', self.announce_voice.get()))
        self.announce_voice.pack(side=tk.LEFT, padx=4)
        ttk.Label(row, text="(now playing + song-request messages; Default = Announcements tab voice)",
                  style='Hint.TLabel').pack(side=tk.LEFT)

        row = ttk.Frame(frame)
        row.pack(fill=tk.X, padx=6, pady=2)
        ttk.Label(row, text="Song requests in chat (!sr link or song name):").pack(side=tk.LEFT)
        self.requests_var = tk.StringVar(value=e.get('requests'))
        for value, text in (('off', 'Off'), ('admins', 'Admins only'), ('everyone', 'Everyone')):
            ttk.Radiobutton(row, text=text, value=value, variable=self.requests_var,
                            command=lambda: e.set('requests', self.requests_var.get())).pack(side=tk.LEFT, padx=4)
        ttk.Label(row, text="  Max length").pack(side=tk.LEFT)
        self.max_len_var = tk.StringVar(value=str(e.get('request_max_minutes')))
        max_box = ttk.Spinbox(row, from_=0, to=180, width=4, textvariable=self.max_len_var, command=self._save_max_len)
        max_box.pack(side=tk.LEFT, padx=2)
        max_box.bind('<FocusOut>', lambda ev: self._save_max_len())
        ttk.Label(row, text="min (0 = any; admins have no limit)").pack(side=tk.LEFT)

        row = ttk.Frame(frame)
        row.pack(fill=tk.X, padx=6, pady=2)
        ttk.Label(row, text="!sr words search:").pack(side=tk.LEFT)
        self.request_source_var = tk.StringVar(value=e.get('request_source'))
        for value, text in (('youtube', 'YouTube'), ('library', 'My library'), ('library_first', 'My library, then YouTube')):
            ttk.Radiobutton(row, text=text, value=value, variable=self.request_source_var,
                            command=lambda: e.set('request_source', self.request_source_var.get())).pack(side=tk.LEFT, padx=4)
        self.approval_var = tk.BooleanVar(value=e.get('request_approval'))
        self.approval_admins_var = tk.BooleanVar(value=e.get('approval_admins_skip'))
        approval_row = ttk.Frame(frame)
        approval_row.pack(fill=tk.X, padx=6, pady=2)
        ttk.Checkbutton(approval_row, text="Requests wait for my OK (Requests tab, or !approve / !deny)",
                        variable=self.approval_var,
                        command=lambda: e.set('request_approval', self.approval_var.get())).pack(side=tk.LEFT)
        ttk.Checkbutton(approval_row, text="except admins' requests", variable=self.approval_admins_var,
                        command=lambda: e.set('approval_admins_skip', self.approval_admins_var.get())).pack(side=tk.LEFT, padx=12)
        ttk.Label(approval_row, text="Waiting songs per person").pack(side=tk.LEFT, padx=(12, 2))
        self.request_limit_var = tk.StringVar(value=str(e.get('request_limit')))
        limit_box = ttk.Spinbox(approval_row, from_=0, to=20, width=4, textvariable=self.request_limit_var,
                                command=self._save_request_limit)
        limit_box.pack(side=tk.LEFT, padx=2)
        limit_box.bind('<FocusOut>', lambda ev: self._save_request_limit())
        ttk.Label(approval_row, text="(0 = no limit; admins aren't limited)", style='Hint.TLabel').pack(side=tk.LEFT)
        vote_row = ttk.Frame(frame)
        vote_row.pack(fill=tk.X, padx=6, pady=2)
        self.vote_skip_var = tk.BooleanVar(value=e.get('vote_skip'))
        ttk.Checkbutton(vote_row, text="Players can vote to skip a song (!skip)", variable=self.vote_skip_var,
                        command=lambda: e.set('vote_skip', self.vote_skip_var.get())).pack(side=tk.LEFT)
        ttk.Label(vote_row, text="Votes needed").pack(side=tk.LEFT, padx=(12, 2))
        self.vote_skip_votes_var = tk.StringVar(value=str(e.votes_needed()))
        votes_box = ttk.Spinbox(vote_row, from_=1, to=20, width=4, textvariable=self.vote_skip_votes_var,
                                command=self._save_vote_skip_votes)
        votes_box.pack(side=tk.LEFT, padx=2)
        votes_box.bind('<FocusOut>', lambda ev: self._save_vote_skip_votes())
        self.vote_skip_requester_var = tk.BooleanVar(value=e.get('vote_skip_requester'))
        ttk.Checkbutton(vote_row, text="whoever requested the song can skip it alone",
                        variable=self.vote_skip_requester_var,
                        command=lambda: e.set('vote_skip_requester', self.vote_skip_requester_var.get())
                        ).pack(side=tk.LEFT, padx=12)
        ttk.Label(vote_row, text="(admins' !skip always skips)", style='Hint.TLabel').pack(side=tk.LEFT)
        self.scrobble_var = tk.BooleanVar(value=e.get('scrobble'))
        ttk.Checkbutton(row, text="Tell my music server what was played (scrobble)", variable=self.scrobble_var,
                        command=lambda: e.set('scrobble', self.scrobble_var.get())).pack(side=tk.LEFT, padx=(16, 0))

        row = ttk.Frame(frame)
        row.pack(fill=tk.X, padx=6, pady=(2, 6))
        ttk.Label(row, text="Output:").pack(side=tk.LEFT)
        self.output_combo = ttk.Combobox(row, width=55, state='readonly',
                                         values=["Same as the TTS"] + e.list_output_devices())
        self.output_combo.set(e.get('output_device') or "Same as the TTS")
        self.output_combo.bind('<<ComboboxSelected>>', lambda ev: self._set_output())
        self.output_combo.pack(side=tk.LEFT, padx=4)
        ttk.Label(row, text="(pick your speakers here to test without going through the mic)",
                  style='Hint.TLabel').pack(side=tk.LEFT)

        row = ttk.Frame(frame)
        row.pack(fill=tk.X, padx=6, pady=(0, 6))
        ttk.Label(row, text="ffmpeg (plays all music and sounds):").pack(side=tk.LEFT)
        self.ffmpeg_var = tk.StringVar()
        ttk.Label(row, textvariable=self.ffmpeg_var, style='Hint.TLabel').pack(side=tk.LEFT, padx=6)
        self.ffmpeg_btn = ttk.Button(row, text="Download ffmpeg", command=e.update_ffmpeg)
        self.ffmpeg_btn.pack(side=tk.LEFT, padx=4)

    def _bind_keys(self):
        def unless_typing(action):
            def handler(event):
                if isinstance(event.widget, (tk.Entry, ttk.Entry, ttk.Spinbox, ttk.Combobox)):
                    return None
                action()
                return 'break'
            return handler
        self.win.bind('<space>', unless_typing(self.engine.toggle))
        self.win.bind('<Control-Right>', lambda ev: self.engine.skip())
        self.win.bind('<Control-Left>', lambda ev: self.engine.previous())
        self.win.bind('<Control-s>', lambda ev: self.engine.stop())
        self.win.bind('<Delete>', unless_typing(self._remove_selected))
        self.win.bind('<Control-Up>', lambda ev: self._move(-1))
        self.win.bind('<Control-Down>', lambda ev: self._move(1))
        self.win.bind('<Control-o>', lambda ev: self._add_files())
        self.win.bind('<Control-f>', lambda ev: (self.yt_entry.focus_set(), self.yt_entry.select_range(0, tk.END)))

    # ------------------------------------------------------------------ actions
    def _set_volume(self):
        value = int(float(self.volume_var.get()))
        self.volume_label.config(text=f"{value}%")
        self.engine.settings['volume'] = value  # live; saved when the slider is released (below)
        if getattr(self, '_volume_job', None):
            self.win.after_cancel(self._volume_job)
        self._volume_job = self.win.after(500, self.engine._save)

    def _save_duck_level(self):
        try:
            self.engine.set('duck_level', max(0, min(100, int(self.duck_level_var.get()))))
        except ValueError:
            self.duck_level_var.set(str(self.engine.get('duck_level')))

    def _save_request_limit(self):
        try:
            self.engine.set('request_limit', max(0, min(20, int(self.request_limit_var.get()))))
        except ValueError:
            self.request_limit_var.set(str(self.engine.get('request_limit')))

    def _save_vote_skip_votes(self):
        try:
            self.engine.set('vote_skip_votes', max(1, min(20, int(self.vote_skip_votes_var.get()))))
        except ValueError:
            pass
        self.vote_skip_votes_var.set(str(self.engine.votes_needed()))

    def _save_max_len(self):
        try:
            self.engine.set('request_max_minutes', max(0, int(self.max_len_var.get())))
        except ValueError:
            self.max_len_var.set(str(self.engine.get('request_max_minutes')))

    def _apply_bass(self):
        """Save the bass setting; a playing song picks it up right away (ffmpeg restarts where it was)"""
        value = int(round(self.bass_var.get()))
        self.bass_var.set(value)
        self.bass_label.config(text=f"{value:+d} dB")
        if value != self.engine.get('bass_db'):
            self.engine.set('bass_db', value)
            if self.engine.state in ('playing', 'paused'):
                self.engine.seek(self.engine.position)

    def _set_output(self):
        choice = self.output_combo.get()
        self.engine.set('output_device', '' if choice == "Same as the TTS" else choice)
        if self.engine.state in ('playing', 'paused'):
            self.engine.seek(self.engine.position)  # reopen on the new device where it left off

    def _seek_release(self, event):
        self._dragging = False
        self.engine.seek(self.pos_var.get())

    def _selected_indices(self):
        return sorted(self.queue_tree.index(item) for item in self.queue_tree.selection())

    def _add_files(self):
        paths = filedialog.askopenfilenames(parent=self.win, title="Add music",
                                            filetypes=[("Audio", " ".join(f"*{x}" for x in sorted(AUDIO_EXTENSIONS))),
                                                       ("All files", "*.*")])
        if paths:
            self.engine.add_files(paths)

    def _add_folder(self):
        folder = filedialog.askdirectory(parent=self.win, title="Add a music folder (includes sub-folders)")
        if folder:
            self.engine.add_folder(folder)

    def _play_selected(self):
        sel = self._selected_indices()
        if sel:
            self.engine.play_now(sel[0])

    def _remove_selected(self):
        sel = self._selected_indices()
        if sel:
            self.engine.remove(sel)

    def _move(self, delta):
        sel = self._selected_indices()
        if len(sel) == 1:
            new = self.engine.move(sel[0], delta)
            self._redraw_queue()
            items = self.queue_tree.get_children()
            if 0 <= new < len(items):
                self.queue_tree.selection_set(items[new])
                self.queue_tree.see(items[new])

    def _clear(self):
        if self.engine.queue and messagebox.askyesno("Clear queue", "Remove everything from the queue?", parent=self.win):
            self.engine.clear()

    def _youtube_go(self):
        text = self.yt_var.get().strip()
        if not text:
            return
        self.engine.add_youtube(text)
        if text.lower().startswith(('http://', 'https://')):
            self.yt_var.set('')

    def _add_results(self, front):
        picked = [self.engine.search_results[self.results_tree.index(i)] for i in self.results_tree.selection()
                  if self.results_tree.index(i) < len(self.engine.search_results)]
        if picked:
            self.engine.add_tracks([dict(t) for t in picked], front=front)
            self.engine.status = f"Added {len(picked)} song(s)" + (" to play next" if front else "")

    # ------------------------------------------------------------------ refresh
    def _redraw_queue(self):
        self._queue_seen = self.engine.queue_version
        selected = self._selected_indices()
        self.queue_tree.delete(*self.queue_tree.get_children())
        total = 0.0
        for n, track in enumerate(list(self.engine.queue), 1):
            total += track.get('duration') or 0
            title = track['title'] + {'youtube': "  [YouTube]", 'subsonic': "  [Library]"}.get(track['source'], "")
            self.queue_tree.insert('', tk.END, values=(n, title, fmt_time(track.get('duration')),
                                                       track.get('requested_by') or ''))
        items = self.queue_tree.get_children()
        for i in selected:
            if i < len(items):
                self.queue_tree.selection_add(items[i])
        self.queue_info_var.set(f"{len(items)} song(s), {fmt_time(total)}")

    def _redraw_results(self):
        self._search_seen = self.engine.search_version
        self.results_tree.delete(*self.results_tree.get_children())
        for track in self.engine.search_results:
            self.results_tree.insert('', tk.END, values=(track['title'], fmt_time(track.get('duration'))))

    def _poll(self):
        e = self.engine
        try:
            track = e.current
            if track and e.state != 'stopped':
                self.title_var.set(track['title'])
                state = {'loading': "Loading...", 'paused': "Paused", 'playing': "Playing"}.get(e.state, '')
                by = f" - requested by {track['requested_by']}" if track.get('requested_by') else ''
                self.info_var.set(state + by)
                duration = track.get('duration') or max(e.position, 1)
                self.seek_scale.configure(to=duration)
                if not self._dragging:
                    self.pos_var.set(min(e.position, duration))
                self.time_var.set(f"{fmt_time(e.position)} / {fmt_time(track.get('duration'))}")
            else:
                self.title_var.set("Nothing playing")
                self.info_var.set("Add music below, then press Play")
                self.pos_var.set(0)
                self.time_var.set("0:00 / 0:00")
            self.play_btn.configure(text="⏸ Pause" if e.state in ('playing', 'loading') else "▶ Play")
            if e.queue_version != self._queue_seen:
                self._redraw_queue()
            if e.search_version != self._search_seen:
                self._redraw_results()
            client = e.subsonic
            self._lib_layout(connected=bool(client))
            if client:
                self.lib_conn_var.set(("Working... " if e.library_busy else "") + f"Connected to {client.url} as {client.user}")
            if e.library_version != self._library_seen:
                self._redraw_library()
            if e.pending_version != self._pending_seen:
                self._redraw_pending()
            self.status_var.set(e.status)
            have = e.ytdlp_path()
            self.ytdlp_var.set("working..." if e.ytdlp_busy else ("yt-dlp ready" if have else "yt-dlp not installed"))
            self.ytdlp_btn.configure(text="Update yt-dlp" if have else "Download yt-dlp",
                                     state=tk.DISABLED if e.ytdlp_busy else tk.NORMAL)
            ffmpeg = e.ffmpeg_path()
            if e.ffmpeg_busy:
                self.ffmpeg_var.set("working...")
            elif not ffmpeg:
                self.ffmpeg_var.set("not installed - one-time ~80 MB download")
            elif Path(ffmpeg).parent == e.app_dir / 'ffmpeg':
                self.ffmpeg_var.set("ready (in the TTS folder)")
            else:
                self.ffmpeg_var.set("ready (installed on this PC)")
            self.ffmpeg_btn.configure(text="Update ffmpeg" if ffmpeg else "Download ffmpeg",
                                      state=tk.DISABLED if e.ffmpeg_busy else tk.NORMAL)
        except tk.TclError:
            return  # window is closing
        self._poll_job = self.win.after(250, self._poll)
