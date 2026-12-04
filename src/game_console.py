"""
Console commands in the game, run by TF2Speech (for "after a map change, run ...")

The game drops the microphone on every map change, and a bot that sits in spectator has nobody to press its
keys. TF2 has no config that a client runs per map (class configs only run for players who pick a class), so
the commands are sent from outside: over the game's own remote console, the way tf2_bot_detector and
TF2Spectator do it. That needs, once:

  1. "-usercon" in the game's launch options (Steam) - without it the game has no remote console at all;
  2. a few lines the game runs when it starts (written by write_setup into tf2speech_console.cfg, which
     autoexec.cfg runs): they set a password and a port and start the listener.

Only programs that know the password can use it. The listener is on every network address of the PC (the game
does not offer "this PC only" without breaking normal play), so the password is long and random, and the game
itself bans addresses that keep guessing.

Nothing here reads or changes the game's memory or files other than the two config files named above.
"""

import logging
import re
import secrets
import shutil
import socket
import struct
import threading
import time
from pathlib import Path

logger = logging.getLogger(__name__)

HOST = "127.0.0.1"
CFG_NAME = "tf2speech_console"          # tf2speech_console.cfg in the game's cfg folder
LAUNCH_OPTION = "-usercon"
AUTH, AUTH_RESPONSE, EXEC, RESPONSE = 3, 2, 2, 0

REFUSED = "refused"        # nothing is listening: game not running, or its remote console is not set up
BUSY = "busy"              # no answer in time: the game is loading, or something else has that port
PASSWORD = "password"      # the game has another password than TF2Speech


class ConsoleError(Exception):
    """.reason is REFUSED, BUSY or PASSWORD"""
    def __init__(self, reason, detail=""):
        super().__init__(detail or reason)
        self.reason = reason


def new_password():
    return secrets.token_hex(12)


def new_port():
    return 40000 + secrets.randbelow(9000)


def _packet(ident, kind, body):
    data = struct.pack("<ii", ident, kind) + body.encode("utf-8", errors="replace") + b"\x00\x00"
    return struct.pack("<i", len(data)) + data


def _read(sock):
    """One packet: (id, type, text)"""
    def exactly(count):
        chunks = b""
        while len(chunks) < count:
            more = sock.recv(count - len(chunks))
            if not more:
                raise ConnectionError("the game closed the connection")
            chunks += more
        return chunks
    size = struct.unpack("<i", exactly(4))[0]
    if not 10 <= size <= 65536:
        raise ConnectionError("not a remote console answer")
    data = exactly(size)
    ident, kind = struct.unpack("<ii", data[:8])
    return ident, kind, data[8:-2].decode("utf-8", errors="replace")


def run(commands, port, password, timeout=3.0):
    """Run console text in the game ("voicetoggleon", "jointeam spectate; voicetoggleon") and return what the
    console printed. Raises ConsoleError. One short connection per call."""
    try:
        sock = socket.create_connection((HOST, int(port)), timeout=timeout)
    except ConnectionRefusedError as e:
        raise ConsoleError(REFUSED, str(e))
    except OSError as e:
        raise ConsoleError(BUSY, str(e))
    try:
        sock.settimeout(timeout)
        sock.sendall(_packet(1, AUTH, password))
        while True:
            ident, kind, _ = _read(sock)
            if kind == AUTH_RESPONSE:
                if ident == -1:
                    raise ConsoleError(PASSWORD, "the game did not accept the password")
                break
        # The answer to a command can come in several packets, or be empty. An empty packet sent after it is
        # answered when the command's own answer is complete - the usual way to know where it ends.
        sock.sendall(_packet(2, EXEC, commands))
        sock.sendall(_packet(3, RESPONSE, ""))
        printed = []
        while True:
            ident, kind, text = _read(sock)
            if ident == 3:
                break
            if ident == 2:
                printed.append(text)
        return "".join(printed)
    except ConsoleError:
        raise
    except (socket.timeout, TimeoutError) as e:
        raise ConsoleError(BUSY, str(e) or "no answer in time")
    except OSError as e:
        raise ConsoleError(BUSY, str(e))
    finally:
        try:
            sock.close()
        except OSError:
            pass


def explain(error):
    """A ConsoleError in words for the window"""
    if error.reason == REFUSED:
        return ("The game's console is not reachable. Is the game running? It needs -usercon in its launch "
                "options (Steam), and \"Set up the game\" must have been done before the game was started.")
    if error.reason == PASSWORD:
        return ("The game has a different password. Press \"Set up the game\" again, then restart the game.")
    return "The game did not answer in time (it may still be loading)."


# ------------------------------------------------------------------ the game's side: two config files
def setup_lines(port, password):
    return ["// Written by TF2Speech (Settings > After a map change). Lets TF2Speech run console commands in",
            "// the game, for example to turn the microphone back on after a map change. It only works when the",
            "// game is started with -usercon in its launch options. To switch it off: delete this file and the",
            "// line \"exec " + CFG_NAME + "\" in autoexec.cfg.",
            "ip 0.0.0.0",
            "sv_rcon_whitelist_address 127.0.0.1",
            'rcon_password "%s"' % password,
            "hostport %d" % int(port),
            "net_start"]


def _autoexec(cfg):
    """The autoexec.cfg the game really runs: with mastercomfig that is cfg/overrides/autoexec.cfg"""
    cfg = Path(cfg)
    override = cfg / "overrides" / "autoexec.cfg"
    return override if override.is_file() else cfg / "autoexec.cfg"


_EXEC_LINE = re.compile(r'^[^/\n]*\bexec\s+"?' + CFG_NAME + r'(\.cfg)?\b', re.I | re.M)


def setup_state(cfg, port, password):
    """What is already in place in the game's cfg folder: (file is there and current, autoexec runs it)"""
    cfg = Path(cfg)
    ours = cfg / (CFG_NAME + ".cfg")
    current = False
    try:
        current = ours.read_text(encoding="utf-8", errors="ignore").splitlines() == setup_lines(port, password)
    except OSError:
        pass
    runs = False
    try:
        runs = bool(_EXEC_LINE.search(_autoexec(cfg).read_text(encoding="utf-8", errors="ignore")))
    except OSError:
        pass
    return current, runs


def write_setup(cfg, port, password):
    """Write tf2speech_console.cfg and make autoexec.cfg run it (autoexec.cfg is copied aside first, once).
    Returns the lines of what was done, for the window and the log - never the password."""
    cfg = Path(cfg)
    done = []
    ours = cfg / (CFG_NAME + ".cfg")
    ours.write_text("\n".join(setup_lines(port, password)) + "\n", encoding="utf-8")
    done.append("wrote %s" % ours)
    auto = _autoexec(cfg)
    text = ""
    if auto.is_file():
        text = auto.read_text(encoding="utf-8", errors="ignore")
    if _EXEC_LINE.search(text):
        done.append("%s already runs it" % auto.name)
    else:
        if auto.is_file():
            keep = auto.with_name(auto.name + ".before-tf2speech")
            if not keep.exists():
                shutil.copy2(auto, keep)
                done.append("kept a copy of %s as %s" % (auto.name, keep.name))
        with open(auto, "a", encoding="utf-8") as f:
            f.write(("" if not text or text.endswith("\n") else "\n") + "exec " + CFG_NAME + "\n")
        done.append("added the line \"exec %s\" to %s" % (CFG_NAME, auto))
    return done


# ------------------------------------------------------------------ knowing when a map has loaded
class MapWatcher:
    """Fed every new line of the game's console log; calls on_loaded(map name) once per map load.

    A load looks like this in the log (the lines must match exactly, so a player's chat or name can't fake one:
    a chat line always has " :  " in it):
        Map: pl_upward
        ...
        Client reached server_spawn.
        ... (the map loads) ...
        Redownloading all lightmaps
    The last line comes when the map is on screen. A few loads never print it, so a load also counts as done
    FALLBACK seconds after "Client reached server_spawn."."""
    FALLBACK = 45

    def __init__(self, on_loaded):
        self.on_loaded = on_loaded
        self.map = None
        self.loading = False
        self._timer = None
        self._lock = threading.Lock()

    def line(self, text):
        text = text.strip()
        if text.startswith("Map: ") and " : " not in text and len(text.split()) == 2:
            with self._lock:
                self.map = text[5:].strip()
                self.loading = False
                self._cancel()
        elif text == "Client reached server_spawn.":
            with self._lock:
                if self.map:
                    self.loading = True
                    self._cancel()
                    self._timer = threading.Timer(self.FALLBACK, self._done)
                    self._timer.daemon = True
                    self._timer.start()
        elif text == "Redownloading all lightmaps":
            self._done()

    def _cancel(self):
        if self._timer:
            self._timer.cancel()
            self._timer = None

    def _done(self):
        with self._lock:
            if not self.loading:
                return
            self.loading = False
            self._cancel()
            name = self.map
        try:
            self.on_loaded(name)
        except Exception as e:
            logger.error(f"After-map-change handler failed: {e}", exc_info=True)

    def stop(self):
        with self._lock:
            self.loading = False
            self._cancel()


class MapCommands:
    """Runs the configured commands in the game a few seconds after each map load. settings() returns
    (enabled, commands, delay seconds, port, password) as they are at that moment; report(text, problem) gets
    one line per load for the window and the log."""
    TRIES = 8             # the game may still be busy right after loading
    TRY_EVERY = 5

    def __init__(self, settings, report):
        self.settings = settings
        self.report = report
        self.watcher = MapWatcher(self.map_loaded)
        self._timer = None
        self._turn = 0

    def line(self, text):
        self.watcher.line(text)

    def map_loaded(self, name):
        enabled, commands, delay, _port, _password = self.settings()
        if not enabled or not commands.strip():
            return
        self._turn += 1
        if self._timer:
            self._timer.cancel()   # a new load before the last one's commands went out: only the new one counts
        self._timer = threading.Timer(max(0.0, float(delay)), self._send, args=(name, self._turn))
        self._timer.daemon = True
        self._timer.start()

    def _send(self, name, turn):
        last = None
        for attempt in range(self.TRIES):
            if turn != self._turn:
                return
            enabled, commands, _delay, port, password = self.settings()
            if not enabled or not commands.strip():
                return
            try:
                run(commands, port, password)
                self.report(f"After the map change to {name}: ran \"{commands}\" in the game", False)
                return
            except ConsoleError as e:
                last = e
                if e.reason == PASSWORD:
                    break
            if attempt < self.TRIES - 1:
                time.sleep(self.TRY_EVERY)
        if last is not None and turn == self._turn:
            self.report(f"After the map change to {name}: could not run the commands. {explain(last)}", True)

    def stop(self):
        self._turn += 1
        if self._timer:
            self._timer.cancel()
            self._timer = None
        self.watcher.stop()
