# TF2Speech

Text-to-Speech for Team Fortress 2 voice chat: DECtalk, Windows voices, free Piper voices and CHIMERA, a simulated voice that also sings - with a DJ, a chat soundboard and admin controls.

A spiritual successor to the original TF2Speech program, allowing players to communicate via text-to-speech through in-game voice chat.

![TF2Speech](https://img.shields.io/badge/TF2-Speech-orange) ![Python](https://img.shields.io/badge/Python-3.11+-blue) ![Windows](https://img.shields.io/badge/Platform-Windows-lightgrey)

---

## Features

- **DECtalk Voices** - Classic text-to-speech from the 90s (Moonbase Alpha style!)
- **SAPI5 Voices** - Windows built-in voices (Microsoft David, Zira, etc.)
- **Multiple Voice Profiles** - 9 DECtalk voices + all installed Windows voices
- **Chat Commands** - Users can change voices with `/v` commands
- **Admin Controls** - Block, mute and stop speech, manage permissions
- **Random Voice Assignment** - New users automatically get unique voices
- **Phoneme Support** - Full DECtalk phoneme control for songs and sound effects
- **DECtalk Auto-Switch** - DECtalk commands (`[:np]`, `[dah<600,20>]`...) sent with a normal voice are spoken with DECtalk instead of read out as gibberish
- **Mutes & Spam Guard** - Temporary mutes, plus automatic muting of copy-paste spam
- **Multiple Games** - Add any Source game (L4D2, GMod, CS:S...) with its own log file, admins and block list
- **DJ** *(new)* - Play music from your PC, your Subsonic/Navidrome library or YouTube into voice chat, with a queue, ducking under TTS, chat song requests (with optional approval) and vote skipping
- **Soundboard** *(new)* - Sven Co-op style chat sounds: type `yee`, everyone hears it
- **More voices** *(new)* - Make Windows' extra voices usable, and download free natural-sounding [Piper](https://github.com/rhasspy/piper) voices in dozens of languages with one click
- **Updates itself** *(new)* - Finds new releases on GitHub and updates with one click, keeping your settings
- **Retro voices** *(new in v1.2.0)* - SAM, the 1982 Commodore 64 / Atari / Apple II voice, built in with its six original presets, and classic eSpeak NG robot voices as a free one-click download
- **Classic SAPI 4 voices** *(new, optional)* - If the old SAPI 4 voices are installed on your PC (Microsoft Sam 4.0, L&H TruVoice...), they work too - including a ready-made BonziBuddy voice
- **32-bit Windows voices** *(new in v1.2.7)* - Voices made for 32-bit programs only, such as Loquendo's, work too, without TextAloud
- **TextAloud voices** *(new, optional)* - If you own voices that only run inside TextAloud (e.g. Acapela Will From Afar), TF2Speech can use them through TextAloud, completely hidden
- **Chimera** *(new in v1.2.2)* - A simulated human voice that speaks and sings: 19 character voices plus your own, `!sing` in chat, harmony voices or a barbershop quartet singing along, and a studio window for songs
- **Mic back on after a map change** *(new in v1.2.2)* - The game drops your mic on every map change; TF2Speech can turn it back on by itself, or run any console commands you choose (send a bot to spectator, for example)
- **Volume tab** *(new in v1.2.6)* - Every volume in one place: overall, one for each kind of voice, one of its own for any single voice (up to 200%), and the music and sound sliders
- **New look** *(new)* - A flat Light / Dark / Match Windows look, or the Classic look; every part resizes smoothly, tabs scroll instead of getting cut off, sharp at any Windows scaling

---

## Requirements

- Windows 10/11
- [VoiceMeeter](https://vb-audio.com/Voicemeeter/) (free virtual audio cable)
- Team Fortress 2
- Python 3.11+ (only if building from source)

Nothing else needs installing. The DJ and soundboard use two free tools that TF2Speech downloads for you with one click the first time you use them (see [Third-party tools](#third-party-tools)).

---

## Installation

### Option A: Download Pre-Built Release (Recommended)

1. Go to [Releases](https://github.com/Huskiefluff/Tf2Speech/releases)
2. Download the latest `.zip` file
3. Extract to any folder
4. Run `TTS_TF2_64BIT.exe`

Your settings are saved in `config.json` next to the exe.

From v1.1.2 on, TF2Speech **updates itself**: when a new release is out, a bar at the top of its window offers **Update now** (see [Updates](#updates)).

The zip also has `VOICES.txt` (every kind of voice TF2Speech can use and what the optional ones need), `CHANGELOG.txt` and the licences of everything built into the exe (`THIRD-PARTY-NOTICES.txt`).

### Option B: Build From Source

1. Clone the repository:
   ```
   git clone https://github.com/Huskiefluff/Tf2Speech.git
   ```

2. Run `build.bat` - it installs the Python dependencies and builds the exe into `dist\`.
   Rebuilding keeps everything you already have in `dist\` (settings, block lists, downloaded tools).

   Or do it by hand:
   ```
   pip install -r requirements.txt
   pyinstaller build_specs/build_64bit_final.spec
   ```

3. Find the executable in `dist/`

The small SAPI 4 helper `src/sapi4_tts.exe` comes ready-built. To rebuild it after changing `tools/sapi4_tts/sapi4_tts.cpp`, run `tools/sapi4_tts/build_sapi4_tts.bat` (needs the Visual Studio C++ build tools). The same goes for the helper for 32-bit Windows voices, `src/sapi32_tts.exe` (`tools/sapi32_tts/build_sapi32_tts.bat`), and for SAM: `src/sam.exe` is built from `tools/sam/src` by `tools/sam/build_sam.bat`.

`src/chimera.exe` (the CHIMERA vocal synth) comes ready-built too; [tools/chimera](tools/chimera) has our patch and the steps to rebuild it with Rust.

To make a release zip after building: `python tools/make_release.py 1.1.0` (same Python that built the exe) - it adds `tts.cfg`, the notes in `release_files/` and the licence notices, and nothing personal from `dist\`.

To run without building: `python src/main_32bit_simple.py`

---

## Setup Guide

### Step 1: Install VoiceMeeter

1. Download [VoiceMeeter](https://vb-audio.com/Voicemeeter/) (the free basic version works fine)
2. Install and restart your computer
3. Open VoiceMeeter at least once to initialize the virtual audio devices

### Step 2: Configure Windows Sound Settings

1. Open **Windows Sound Settings** (right-click speaker icon → Sound settings → More sound settings)
2. **Playback** tab: keep your normal speakers/headphones as the **default device**
3. **Recording** tab: make `Voicemeeter Out B1` (older versions: "VoiceMeeter Output") the **default device**. TF2 has no microphone picker - it always uses the Windows default recording device, so this is how the TTS gets into the game.

### Step 3: Configure TF2Speech

1. Launch `TTS_TF2_64BIT.exe`
2. In the **Audio Devices** tab, select `VoiceMeeter Input`
3. In the **Settings** tab, type or paste the full path of TF2's log into **Game Log File**, e.g.
   `C:\Program Files (x86)\Steam\steamapps\common\Team Fortress 2\tf\log.txt`
   - It must be *your* TF2 folder. If Steam has TF2 on another drive it's something like `D:\SteamLibrary\steamapps\common\Team Fortress 2\tf\log.txt`. Not sure? In Steam, right-click TF2 → Manage → Browse local files, open the `tf` folder, and copy the path from the address bar (then add `\log.txt`).
   - No quotes around it. `log.txt` itself only appears once TF2 has started with `tts.cfg` (Step 4) - that's fine, TF2Speech waits for it.
4. Set **Admin Username** to your exact TF2 name (so your stop/block/mute keys work)
5. Configure voices as desired, then press **✓ Apply**
6. Press **Start TTS** - the window says "TTS started". From then on TF2Speech starts listening by itself whenever you open it (**Settings → Start-up → Start TTS when TF2Speech opens** - untick it if you'd rather press Start TTS yourself).

### Step 4: Configure Team Fortress 2

Copy the `tts.cfg` file from the `tf2_cfg` folder (or the release zip) to your TF2 cfg folder:
```
Steam\steamapps\common\Team Fortress 2\tf\cfg\
```

Add this line to your `autoexec.cfg` in that same folder (create it with Notepad if it doesn't exist):
```
exec tts.cfg
```

Start TF2 and open the console (`~`): it should say **TTS Config has been sucessfully loaded**. If it doesn't:
- Windows may have saved the file as `autoexec.cfg.txt` or `tts.cfg.txt`. Turn on file name extensions (File Explorer → View → Show → File name extensions) and remove the `.txt`.
- Using **mastercomfig**? Put `exec tts.cfg` in `tf\cfg\overrides\autoexec.cfg` instead.
- You can always load it by hand: type `exec tts.cfg` in the console.

**What tts.cfg does:**
- `con_logfile log.txt` - Creates the log file that TF2Speech reads
- `voice_loopback 1` - Lets you hear your own TTS output
- Sets up keybinds for TTS controls

### Step 5: Configure VoiceMeeter Routing

1. Open VoiceMeeter
2. Under **Hardware Input 1**, select your microphone and enable **B1** on that strip (so others hear your mic)
3. Under **Hardware Out (A1)**, select your speakers/headphones
4. Enable **A1** on the "Voicemeeter VAIO" strip (so TTS plays to your ears)
5. Enable **B1** on the "Voicemeeter VAIO" strip (so TTS goes to virtual mic)

### Step 6: Turn on voice in TF2

1. In TF2, go to **Options → Voice** and make sure voice is enabled. (There's no microphone setting there - TF2 uses the Windows default recording device from Step 2.)
2. Press **Numpad Enter** to turn your mic on. It stays on until you press it again, and it has to be on for people to hear the TTS.
3. The game switches the mic off again on every map change. TF2Speech can turn it back on for you: see [After a map change](#after-a-map-change).

### Step 7: Test it

1. Check that TF2Speech says "TTS started" (Step 3)
2. Type `!tts hello everyone` in TF2 chat
3. The chat line shows up in TF2Speech's window and you hear it - and so does everyone else while your mic is on

---

## Usage

### In-Game Keybinds (Default)

| Key | Function |
|-----|----------|
| `Numpad Enter` | Toggle voice (push-to-talk) |
| `Numpad /` | Stop current TTS (!stop) |
| `Numpad -` | Block whoever is talking / last TTS user (!block add) |
| `Numpad +` | Add admin (!admin add) |
| `Numpad *` | Unblock the most recently blocked player (!block clear) |
| `Numpad .` | Mute whoever is talking (!mute) |
| `Numpad 7` / `Numpad 9` | Approve / deny the oldest song request (!approve / !deny) |
| `Numpad 8` | Skip the current song (!skipsong) |

**Tip - silent keys:** the default keys `say` the command, so the whole server sees `!stop`. If you'd rather nobody sees them, use the `echo` versions in `tts.cfg`: put your exact in-game name in them and they only reach your own TF2Speech.

### Chat Commands

**Basic TTS:**
```
!tts Hello world!
```

**Change Voice (temporary, one message):**
```
!tts /v 1 This uses voice 1
!tts /david This uses a custom trigger you made on the Voice Commands tab
```

**Set Your Permanent Voice:**
```
!tts /vt 5
!tts /vt david
```
(A voice number, or the name of a custom trigger. Your voice preference is saved for future messages)

**Sing (when switched on in the Chimera window):**
```
!sing gg everyone, nice game
!sing jingle: we are in the beam
```

The `!tts` prefix can be changed per game in the Settings tab.

### Voice List

**Voices are fully configurable in the Settings tab!** The available SAPI5 voices depend on what's installed on your Windows system. DECtalk voices are included with TF2Speech.

**Default Windows voices (most users have these):**
- Microsoft David Desktop - English (United States)
- Microsoft Zira Desktop - English (United States)

**DECtalk voices (included):**
- Perfect Paul, Harry, Frank, Betty, Wendy, Dennis, Kit, Ursula, Rita

**More voices:** see [Voices](#voices) - Windows' extra voices, free Piper voices (`[Piper] ...`), retro SAM and eSpeak NG voices (`[SAM] ...`, `[eSpeak] ...`) and classic SAPI 4 voices (`[SAPI4] ...`) show up in every voice list.

**Hiding voices:** in the Voice Commands tab, select voices in the list of available voices and press **Hide / Unhide Selected**. Hidden voices are marked *(hidden)* there, left out of every other voice list and never given out at random. Select them and press it again to bring them back.

**Configuring Voice Commands:**
1. Open TF2Speech → Voice Commands tab
2. Map `/v 0`, `/v 1`, `/v 2`, etc. to any available voice
3. You can also create named shortcuts like `/david`, `/harry`, etc.

**Example configuration:**
| Command | Voice |
|---------|-------|
| `/v 0` | Microsoft David |
| `/v 1` | Microsoft Zira |
| `/v 8` | [DECtalk] Perfect Paul |
| `/v 9` | [DECtalk] Harry |
| `/v 10` | [DECtalk] Betty |

*Your setup may vary depending on installed voices and personal preference.*

### Admin Commands

```
!stop          - Stop current speech (and any soundboard sounds)
!block         - Block whoever is talking (or the last TTS user)
!block add     - Same as !block
!block clear   - Unblock the most recently blocked player
!admin add     - Add the last TTS user as admin
!mute          - Mute whoever is talking for the default time (set in the MUTED panel)
!mute 30       - Mute them for 30 minutes
!unmute        - Lift the most recent mute
!skipsong      - Skip the DJ's current song
!skip          - Vote to skip the DJ's current song (any player, when voting is on; an admin skips at once)
!approve       - Approve the oldest song request waiting for your OK
!deny          - Deny it
```

### Mutes & Spam Guard

Mutes are temporary blocks - they run out on their own. Mute from chat (`!mute`), or with **+ Mute** in the MUTED panel, which shows who is muted and for how long.

With **Auto-mute spam** on, a player who sends the same message 3 times in 30 seconds (`7777777`, `aaaaaa`...), or 5 messages in 10 seconds, is muted automatically and their queued messages are dropped. Admins are never auto-muted. The announcement ("... muted for spamming") can be changed on the Announcements tab.

### Multiple Games

TF2Speech reads any Source engine game's console log. In the Settings tab use **+ Add Game** and give it:
- a name
- the log type (Source game, or Deep Rock Galactic chat mod)
- its log file - add `con_logfile log.txt` to that game's `autoexec.cfg`, then pick the `log.txt` it creates (e.g. `...\left4dead2\log.txt`)
- its TTS command

Each game keeps its own admins, block list and TTS command.

---

### After a map change

The game switches your microphone off on every map change. TF2Speech can run console commands in the game a few seconds after each map change, so the mic comes back by itself - and a bot that should sit in spectator can be sent there too.

Set it up once, in **Settings → After a map change**:

1. Press **Set up the game...**. After asking, TF2Speech writes `tf2speech_console.cfg` into the game's `cfg` folder and adds the line `exec tf2speech_console` to `autoexec.cfg` (a copy of your `autoexec.cfg` is kept). This switches on the game's own remote console with a random password.
2. In Steam, right-click the game → **Properties** → **Launch Options**, and add `-usercon`. Restart the game.
3. Press **Test**: it should say the game answered.
4. Tick **Run in the game** and type the commands. The default `voicetoggleon` (from `tts.cfg`) turns the mic on. For a bot: `jointeam spectate; voicetoggleon`. The number is how many seconds to wait after the map has loaded.

After each map change TF2Speech's window says what it ran, or why it could not reach the game.

Only programs that know the password can use the remote console. It listens on your PC's network addresses, so the password is long and random, and the game bans addresses that keep guessing. To switch it all off again, delete `tf2speech_console.cfg` and the `exec tf2speech_console` line.

---

## DJ

Press **🎵 DJ** to open the music player. Music plays through the same output as the TTS, so the server hears it while your voice is on.

- **Your music** - add files or whole folders (mp3, flac, m4a, ogg, wav...)
- **Your library** - connect a Subsonic / Navidrome server (only a login token is saved, never the password): search, playlists, random songs
- **YouTube** - paste a link, or type words to search and pick a result
- **Queue** - reorder, shuffle, repeat, seek; the queue is saved between runs; adding to an empty queue starts playing (can be turned off)
- **Ducking** - the music drops while TTS is talking, then comes back up
- **Even loudness** - quiet and loud songs are levelled out; a **Bass** slider tames TF2's boomy voice codec
- **"Now playing"** - optional announcement through the TTS, in a DJ voice of your choice
- **Song requests** - `!sr <YouTube link or song name>` in chat. Off / admins only / everyone, from YouTube or your library, with a length limit and a limit on waiting songs per person. Players hear whether their request was accepted or denied. Optional **approval**: requests wait in the Requests tab (or `!approve` / `!deny`) until you OK them. Only YouTube links are accepted (any other link would make your PC load a page a stranger chose).
- **Vote to skip** - players type `!skip`; once enough different players have voted (you set how many in the DJ window), the song is skipped and the votes start over with the next one. The player who requested a song can skip it alone (can be turned off), and an admin's `!skip` skips at once. Off until you switch it on.
- **Keyboard** - Space play/pause, Ctrl+→ next, Ctrl+← previous, Ctrl+S stop, Del remove, Ctrl+↑/↓ move, Ctrl+O add files, Ctrl+F YouTube box

---

## Soundboard

Press **🔊 Sounds** to set it up. Inspired by Sven Co-op's ChatSounds plugin.

- Put sound files in the `sounds` folder next to the exe - the file name is the word (`yee.wav` → `yee`). Sub-folders work, and a Sven-style `chatsounds.txt` (lines like `bleh twlz/bleh.wav`) is read too.
- **Just the word** mode: a chat message that is exactly `yee` plays it. **Command** mode: `!s yee` (you pick the command).
- Pitch: `yee 150` plays faster/higher, `yee 70` slower/lower (50-200).
- Sounds play immediately - never queued - over the music (or lowering it, your choice).
- Per-player cooldown, a gap between any two sounds, and a limit on how many play at once.
- Admins only or everyone; blocked and muted players can't use it. `!stop` cuts sounds off.

---

## Chimera

[CHIMERA](https://github.com/jamesondh/chimera-vocal-synth) (by Jameson Hodge, MIT) is a physical model of a human voice - lungs, vocal folds and a moving mouth - built into TF2Speech. Nothing is sampled or trained; every sound is simulated. It is a character voice: harder to follow than DECtalk or the Windows voices, and the slower, lower ones are the clearest.

**Speaking.** 19 voices show up everywhere as `[Chimera] <name>` (Male, Female, Kid, Slow and Clear, Foreman, Big Man, Giant, Tiny, Old Timer, Gravel, Whisper, Robot, Monotone, Announcer, Radio Operator, Megaphone, Ghost, Alien, 8-bit), and the Voices tab lets you make your own. Questions rise at the end, a sentence ending in `!` or typed in capitals is said with excitement, and stretched words are held ("guuuuuys"), as DECtalk does.

**Singing.** The 🎤 Chimera button opens the studio:

- **Sing** - type words and pick a tune (built-in public-domain tunes, your own notes, or a melody made for the words), a singer, a band and a harmony
- **Songs** - saved songs, to listen to or play in game
- **Convert** - turn MusicXML sheet music and MIDI / karaoke files into songs
- **Instruments** - CHIMERA's animal voices played as synths, and effects
- **Chat** - let players sing: `!sing words`, or `!sing jingle: words` to pick the tune (off / admins only / everyone, with a cooldown per player)

**Harmony** can be Off, Low, High, High + low, Full (high, low, bass), or a **Barbershop quartet**: tenor, lead, baritone and bass in close chords, sung with a straight tone, the last chord held.

Songs play where the voices play, in turn with the speech, so `!stop`, mutes and the music ducking apply. The long-form box sings too: pick a `[Chimera]` voice and tick "Sing it".

`chimera.exe` is CHIMERA's command line built with a few additions of ours; the patch and how to build it are in [tools/chimera](tools/chimera).

---

## Voices

The **Voices** tab gets you more voices:

- **Windows voices** - Windows can add voices and languages (Settings → Time & language → Speech → Add voices). Windows keeps those apart from the voices programs like TF2Speech can use, so after adding some press **Make them usable here** - Windows asks for admin permission once - and restart TF2Speech. **Undo** removes them again. Many PCs already have a few of these (e.g. Microsoft Mark).
- **Free voices (Piper)** - natural-sounding neural voices that run on your PC, in dozens of languages. Pick one, press **Download** (20-130 MB each; the small Piper program is fetched the first time) and **Test**. They appear in every voice list as `[Piper] en_US-ryan-medium` and work like the other voices - `!stop`, mutes, the output device and the music ducking all apply. Downloads are checked against the voice list's checksums.

### Retro voices: SAM and eSpeak NG

- **SAM** (Software Automatic Mouth, 1982) - the talking voice of the Commodore 64, the Atari 8-bit computers and the Apple II, built in with its six original presets: `[SAM] SAM`, `Elf`, `Little Robot`, `Stuffy Guy`, `Little Old Lady` and `Extra-Terrestrial`. It's the reverse-engineered C version by Sebastian Macke and others ([s-macke/SAM](https://github.com/s-macke/SAM)), built unmodified as `sam.exe` (source in [tools/sam](tools/sam)). SAM has no licence - its original publisher, Don't Ask Software (later SoftVoice, Inc.), can't be reached and its authors call it abandonware; see `THIRD-PARTY-NOTICES.txt`.
- **eSpeak NG** - classic robot voices: `[eSpeak] Standard`, `Klatt 3`, `Klatt 4` and `Klatt 6`. Press **Download eSpeak NG (13 MB)** in the Voices tab: it fetches eSpeak NG 1.52.0 from its [official GitHub release](https://github.com/espeak-ng/espeak-ng/releases/tag/1.52.0), checks its checksum and unpacks it into the voices folder - nothing is installed in Windows and no admin rights are needed. eSpeak NG is GPL 3.0 and runs as its own program, so it isn't part of TF2Speech.

Both have a **Test** button under **Retro voices** in the Voices tab (their volume is on the [Volume](#volume) tab), and work like every other voice (`!stop`, mutes, the output device, the music ducking).

### Classic SAPI 4 voices (optional)

The old SAPI 4 voices from the late 90s - Microsoft Sam / Mike / Mary 4.0 and their variants, Lernout & Hauspie TruVoice (BonziBuddy's voice) and others - work too, if they are installed on your PC. They appear in every voice list as `[SAPI4] ...`, plus a ready-made **`[SAPI4] Bonzi`** (TruVoice Adult Male #2 at BonziBuddy's pitch and speed). The **Voices** tab shows what was found and has a **Test** button; their volume is on the [Volume](#volume) tab.

You need the Microsoft SAPI 4.0 runtime (`spchapi.exe`) and the voice packages (for example `tv_enua.exe` for TruVoice) installed. These used to be free Microsoft Agent downloads; Microsoft no longer hosts them, and TF2Speech doesn't include or download them. Without SAPI 4 the Voices tab just says it isn't installed.

SAPI 4 voices are 32-bit only, so TF2Speech uses a small 32-bit helper of its own (`sapi4_tts.exe`, source in [tools/sapi4_tts](tools/sapi4_tts), MIT) that says each line into a sound file, which plays like DECtalk - `!stop`, mutes, the output device and the music ducking all apply. SAPI 4 codes typed in chat (like `\Pau=...\`) are read out as text, not obeyed.

**Microsoft Sam's classic sounds** - these are quirks of Sam's own voice, so they need `[SAPI4] Sam` (give it a trigger such as `/sam` on the Voice Commands tab):
```
!tts /sam soi soi soi soi          - Robot sound
!tts /sam dfdfdfdfdfdfdfdfe        - Helicopter
```

### 32-bit Windows voices

Some Windows (SAPI 5) voices were made for 32-bit programs only - Loquendo's, for example. TF2Speech is a 64-bit program and Windows doesn't show it those, so a small 32-bit helper of its own (`sapi32_tts.exe`, source in [tools/sapi32_tts](tools/sapi32_tts), MIT) speaks them through Windows' own speech interface. They appear in every voice list as `[32-bit] ...`; the **Voices** tab says which ones were found. `!stop`, mutes, the output device and the music ducking all apply, and their volume is the Windows voices' (or their own) on the [Volume](#volume) tab. No voices are included.

Voices that only work inside one program, such as NextUp's Acapela voices for TextAloud, are not among them. Control codes typed in chat don't reach these voices.

---

### TextAloud voices (optional)

Some voices sold for TextAloud (for example Acapela "Will From Afar" bought from NextUp) only run inside TextAloud. If TextAloud 3 or 4 is installed, a **TextAloud** tab appears: TF2Speech asks TextAloud to say each line into a sound file and plays it like DECtalk. TextAloud runs on a separate hidden Windows desktop, so its window and any error boxes never appear over your game; if it crashes or freezes it is restarted, and the line falls back to your default voice if needed. Nothing from TextAloud is included - you need your own licensed copy. Without TextAloud this is all invisible.

**The 31-day limit:** TextAloud lets other programs speak through it for only 31 days, counted from the first time a program uses it on that PC - not from when TextAloud was installed. After that it answers "Your TextAloud API Trial period has expired", although TextAloud itself keeps working. TF2Speech then says those lines in your default voice and tells you once, in the chat box and on the TextAloud tab. Reinstalling TextAloud or entering a new licence code does not restart the 31 days, and NextUp no longer sells this connection - but NextUp support (support@nextup.com) may be able to help with your copy. Once they have, click **Find Voices** on the TextAloud tab, or restart TF2Speech. Speaking through TextAloud 4 has been tested and works.

**File format:** TextAloud 4 saves lines as the kind of file set in its own **Settings → Audio File Options → Audio File Format**. Any of them will do: WAV is used as it is, MP3 and WMA are converted by Windows in a few hundredths of a second, and OGG needs the DJ's ffmpeg.

---

### Volume

The **Volume** tab has every volume in one place:

- **Overall volume** turns every voice, and Chimera's songs, up or down together.
- **One voice**: pick a voice from the list and move its slider to give that voice its own volume. It is used in place of the volume of its kind; **Remove its own volume** puts it back. Hidden voices are not in the list.
- **Kinds of voice**: a slider each for Windows voices, DECtalk, Chimera, Piper, TextAloud, SAPI 4, SAM and eSpeak NG - each kind comes out at its own loudness, and these even them out.
- **Music and sounds**: the same sliders as in the Chimera, DJ and Soundboard windows.

The voice sliders go up to 200%, for voices that come out much quieter than the rest. Above 100% the loudest peaks are rounded off rather than cut flat, so a voice gets louder without crackling. Windows itself has nothing above a voice's full volume, so a Windows voice set above 100% is first written to a sound file and then played louder; it then takes its turn like DECtalk and the other kinds, where it would otherwise talk over them.

## Appearance

**Settings → Appearance**: Match Windows, Light, Dark (a flat modern look) or Classic (the original grey look). Drag the dividers between the chat log, the speak box, the tabs and the lists to resize them; a tab that doesn't fit scrolls. The window remembers its size, position and dividers.

---

## Updates

When TF2Speech starts, it asks GitHub whether a newer release exists (a normal request to the GitHub API: no login, and nothing about you or your chat is sent). If there is one, a bar at the top of the window - never a pop-up, so it can't pull you out of a game - offers **Update now**, **What's new** and **Later**.

- **Update now** downloads the release zip and checks it against the SHA-256 checksum GitHub publishes, so a broken or tampered download is never installed.
- The new exe is swapped in (the old one is kept as `TTS_TF2_64BIT.exe.old`), and **Restart now** starts it. Settings, voices, sounds and downloaded tools are kept. If `tts.cfg` changed, yours is kept as `tts.cfg.old` - copy the new one into TF2's `cfg` folder.
- **Settings → Updates** switches the start-up check off, or checks now.
- **Skip this version** on the bar hides that one release; the next one is offered again.
- **Get early versions (newer, less tested)** in Settings → Updates also offers releases that are still being tried out. They change often; leave it off for a settled program.
- **Go back to v…** in Settings → Updates returns to the exe you had before the last update (the `.old` file).

---

## Third-party tools

The DJ, soundboard and Piper voices need a few free tools. They are **not** included in the download - TF2Speech fetches them for you the first time (one click) and keeps them next to the exe. Nothing is installed in Windows.

| Tool | Used for | Downloaded from | License |
|------|----------|-----------------|---------|
| [FFmpeg](https://ffmpeg.org/) | playing music and sounds | [BtbN/FFmpeg-Builds](https://github.com/BtbN/FFmpeg-Builds) (LGPL build, ~80 MB) | LGPL |
| [yt-dlp](https://github.com/yt-dlp/yt-dlp) | finding YouTube audio | the official yt-dlp release | Unlicense |
| [Piper](https://github.com/rhasspy/piper) | free voices | the official Piper release (~22 MB) | MIT |
| [Piper voices](https://huggingface.co/rhasspy/piper-voices) | free voices | the official Piper voice list | each voice's own licence (see its MODEL_CARD) |

If FFmpeg is already installed on your PC (e.g. `winget install ffmpeg`), TF2Speech uses that instead. YouTube changes break yt-dlp now and then - the **Update yt-dlp** button fixes that.

**Built in** (nothing to download): DECtalk, SAM and [CHIMERA](https://github.com/jamesondh/chimera-vocal-synth) (MIT; `chimera.exe` is built from its source with our additions - see [tools/chimera](tools/chimera)). Their licences, and those of everything else inside the exe, are in `THIRD-PARTY-NOTICES.txt` in the download.

---

## DECtalk Phoneme Fun

DECtalk supports phoneme commands for songs and sound effects!

**Change voice mid-sentence:**
```
!tts [:np]Paul says hi [:nb]Betty says hello
```

**Sing a note:**
```
!tts [ah<500,25>]
```
(500ms duration, pitch 25)

**Classic sounds:**
```
!tts aeiou                    - Classic Moonbase Alpha
```
(The robot `soi soi soi soi` and the helicopter `dfdfdfdfdfdfdfdfe` are Microsoft Sam's sounds, not DECtalk's - DECtalk just reads them out. See [Classic SAPI 4 voices](#classic-sapi-4-voices-optional).)

**The Gaben Song:**
```
!tts [ih<300,20>ts<100>tweh<300,22>n<100>tiy<300,25>tweh<300,25>n<100>tiy<300,27>sih<600,30>ks]
```

---

## Troubleshooting

### TTS not speaking / ignores chat
- Does TF2Speech's window say "TTS started"? If not, press **Start TTS** (it starts by itself when TF2Speech opens, unless **Settings → Start-up** is unticked)
- Does chat show up in TF2Speech's window? If not, it isn't reading TF2's log:
  - The Game Log File path must be *your* TF2 folder (check the drive) and end in `\tf\log.txt`, with no quotes around it. Press ✓ Apply, then Start TTS again
  - TF2's console must say "TTS Config has been sucessfully loaded" - see [Step 4](#step-4-configure-team-fortress-2) (`.cfg.txt` file names, mastercomfig)
- Make sure VoiceMeeter is running
- Check that the Audio Device is set to "VoiceMeeter Input" in TF2Speech

### Others can't hear me
- Make `Voicemeeter Out B1` (or "VoiceMeeter Output") the Windows **default recording device** - TF2 always uses that one
- Check VoiceMeeter B1 is enabled on the VAIO strip
- Make sure you're pressing the voice key (Numpad Enter by default)
- After a map change the game turns your mic off: press the voice key again, or let TF2Speech do it ([After a map change](#after-a-map-change))

### DECtalk not working
- DECtalk only works on Windows
- Make sure the `voice_data/dectalk` folder exists with the binaries
- Try SAPI5 voices as a fallback

### Voice sounds choppy
- `voice_buffer_ms` in tts.cfg only changes how *you* hear other players (it's the incoming buffer) - 100 is a good value; lowering it makes others sound choppier to you and doesn't change what they hear from you
- If others hear your TTS cut off, set TF2's voice to push-to-talk / open mic with the voice threshold off
- Check CPU usage — close background applications

### DJ or soundboard silent
- Click **Download ffmpeg** in the DJ window (one time)
- Check the DJ's **Output** - "Same as the TTS" sends it to VoiceMeeter

### YouTube songs won't load
- Click **Update yt-dlp** in the DJ window

### Something went wrong
- Everything is logged to `tts_tf2.log` next to the exe (never what people say in chat)

---

## What's new in v1.2.7

- **TextAloud 4 voices work with TextAloud's own settings.** TextAloud 4 saves its lines as MP3 files unless you change that, and TF2Speech waited for a WAV file, so the default voice spoke instead. It now takes whatever TextAloud saves and converts it - see [TextAloud voices](#textaloud-voices-optional)
- **32-bit Windows voices**: voices made for 32-bit programs only, such as Loquendo's, now show up in every voice list as `[32-bit] ...`, without TextAloud - see [32-bit Windows voices](#32-bit-windows-voices)

---

## What's new in v1.2.6

Everything from the early versions [v1.2.3](#whats-new-in-v123-an-early-version) and [v1.2.5](#whats-new-in-v125-an-early-version) is now in the normal release, plus:

- **Vote to skip songs**: players type `!skip`; once enough different players have voted (you set how many in the DJ window), the song is skipped. Whoever requested the song can skip it alone, and an admin's `!skip` skips at once. Off until you switch it on - see [DJ](#dj)
- **Chimera speaks more clearly again.** On 400 test sentences a speech recogniser gets 21% of the Male voice's words wrong (v1.2.4: 32%) and 21% of the Female's (v1.2.4: 34%). "f" no longer sounds like "h", small words are said in full where English keeps them ("over there", "four of us"), and the Female and Kid voices' vowels are clearer. The engine is now based on its author's version of 21 December 2026
- **TextAloud**: when its 31-day trial for other programs runs out, TF2Speech says so once and says whom to ask, instead of failing line after line - see [TextAloud voices](#textaloud-voices-optional)

---

## What's new in v1.2.5 (an early version)

Offered only to people who tick **Get early versions** in Settings → Updates.

- **A Volume tab** with every volume in one place: an overall volume, a volume of its own for any single voice, a slider for each kind of voice, and the music and sound sliders of the Chimera, DJ and Soundboard windows - see [Volume](#volume)
- **Voices up to 200%**, for voices that come out much quieter than the rest; the loudest peaks are rounded off rather than cut flat. Windows voices can go above 100% too
- The volume sliders that were on the Voices tab are now on the Volume tab
- With the TextAloud fix of v1.2.4

---

## What's new in v1.2.4

- Fixed: **TextAloud voices on a Windows that writes decimals with a comma** (Spanish, German, French and others). TextAloud could refuse the sound format TF2Speech asks for (`'22.05' is not a valid floating point value`), and the line was then spoken by the default voice. TF2Speech now asks again with a comma and remembers which form worked

---

## What's new in v1.2.3 (an early version)

Offered only to people who tick **Get early versions** in Settings → Updates.

- **Chimera speaks more clearly.** Compared sound by sound with recordings of real speakers and checked by ear: "w" no longer sounds like "l", "l", "ch" and "j" are clearer, "store" no longer sounds like "star", "th" survives before "d" and "t" ("fourth time"), and speech has more melody. On 400 test sentences a speech recogniser gets 28% of the Male voice's words wrong (was 32%) and 29% of the Female's (was 34%)
- **Words are read by their sentence**: "that was close" / "close the door", "no use" / "use it", "a new record" / "record this"
- **Game words and new words**: uber, medigun, engie, jarate and more are said properly, and unknown words are read as a known word with an ending or as two words joined ("headshots", "stickybomb") where Chimera used to guess letter by letter
- **The Female Chimera voice** is retuned for speaking (less airy)
- **Singing**: the built-in tunes put every word on its own note again
- **Updates**: early versions, **Skip this version**, and **Go back** to the version you had before - see [Updates](#updates)

---

## What's new in v1.2.2

- **Chimera: a voice that sings.** A simulated human voice built in: 19 character voices as `[Chimera] <name>` plus your own, with questions that rise and exclamations that sound excited. The 🎤 Chimera button opens a studio to sing words to a tune, with harmony voices or a barbershop quartet, a song library, and MusicXML / MIDI / karaoke conversion. Players can use `!sing words` in chat once you switch it on. See [Chimera](#chimera)
- **Mic back on after a map change.** New in Settings: TF2Speech can run console commands in the game a few seconds after every map change - by default `voicetoggleon`, so you no longer press Numpad Enter each map. A bot can be sent to spectator the same way. Off until you set it up: see [After a map change](#after-a-map-change)
- **The voice toggle takes names**: `/vt david` works like `/vt 5`, with the name of a custom trigger
- **TextAloud 4 is recognised** (its tab did not appear, and after an upgrade from 3 every line for one of its voices stalled for about 12 seconds). Speaking through TextAloud 4 could not be tested yet - see the 31-day limit under [TextAloud voices](#textaloud-voices-optional)
- With TextAloud uninstalled, its tab no longer stays behind

---

## What's new in v1.2.1

- **Only one copy of TF2Speech runs at a time.** Starting it again - easy to do while the window takes a few seconds to appear - brings the open window to the front. Two copies both read the chat, so every line was spoken twice
- Fixed: starting a second copy could break the one already running (DECtalk and the other built-in voices went silent and the update check failed until a restart)
- **Problems leave a trace.** `tts_tf2.log` now gets a "Setup check" when TF2Speech opens (is the Game Log File there and being written, is `tts.cfg` in the game's cfg folder and run by `autoexec.cfg`, where speech goes, does the DJ have its tools), the reason whenever the DJ can't play, add or find a song, and errors and crashes that used to vanish without a word. Still never what people say in chat, and never a song's name
- Fixed: when the game started its log file again while TF2Speech was running, nothing was spoken until a restart
- When the Game Log File isn't there, Start TTS says so instead of only "TTS started"
- A Game Log File path pasted with quotes around it ("Copy as path") now works

---

## What's new in v1.2.0

- **Retro voices** (Voices tab): SAM, the 1982 Commodore 64 / Atari / Apple II voice, is built in with its six original presets (`[SAM] SAM`, `Elf`, `Little Robot`, `Stuffy Guy`, `Little Old Lady`, `Extra-Terrestrial`), and eSpeak NG robot voices (`[eSpeak] Standard`, `Klatt 3`, `Klatt 4`, `Klatt 6`) are one free 13 MB download - see [Retro voices](#retro-voices-sam-and-espeak-ng)
- **Speech is on as soon as TF2Speech opens** - no more pressing Start TTS every time. **Settings → Start-up → Start TTS when TF2Speech opens** turns it off
- When downloading Piper or a Piper voice fails, the reason is shown again

---

## What's new in v1.1.3

- DECtalk no longer stops working after TF2Speech has been open for a while: Windows' own Temp clean-up could delete the folder its sound files go in, and every DECtalk line failed until a restart. The folder is now made again whenever it's missing.

---

## What's new in v1.1.2

- **Updates:** TF2Speech checks GitHub for a new version when it starts and can update itself with one click (see [Updates](#updates))
- Emoji and text smileys are said by name in every voice, like Windows' David does: 🙂 "slightly smiling face", `:)` "smiley face"
- Piper voices spell out short capital abbreviations (PST, GG, TF2) instead of saying them as words
- DJ: requests for age-restricted YouTube videos are denied with a short message - TF2Speech never uses anyone's YouTube login
- Piper and the DJ's helper programs run at a lower priority, so TF2 always goes first (fewer micro-stutters)

---

## What's new in v1.1.1

- DECtalk songs cut off by TF2's chat length limit are sung (the unfinished last note is dropped) instead of read out as brackets and numbers
- One note after a `[` - like `[dah<2000,24>]` - is enough for a message to count as DECtalk singing; a stray `[` or brackets around normal words don't count
- DJ: YouTube songs play again - YouTube started refusing its audio links to anything but yt-dlp (songs started and ended at once), so yt-dlp now fetches the audio itself; if a song can't play, the DJ window says why
- Silent keys (the `echo` versions in `tts.cfg`) work on the first press - TF2 often writes them scrambled, which TF2Speech now understands (from admins only; `!admin add` still has to come through exactly)
- Chat lines are only read once TF2 has finished writing them, so a message is never cut in two and a command is never handled twice

---

## What's new in v1.1.0

- **New:** flat Light / Dark / Match Windows look or Classic; resizable sections, smooth resizing, scrolling tabs, remembers its size, sharp at any Windows scaling
- **New:** Voices tab - make Windows' extra voices usable, download free Piper voices
- **New:** optional classic SAPI 4 voices (Microsoft Sam 4.0, TruVoice...) with a ready-made `[SAPI4] Bonzi`
- **New:** optional TextAloud voices (e.g. Acapela Will From Afar), with TextAloud hidden away and crash-proofed
- **New:** DJ window (local music, Subsonic/Navidrome library, YouTube, queue, ducking, bass control, "now playing", chat song requests with spoken confirmations, approval and per-person limits)
- **New:** Chat soundboard (Sven Co-op ChatSounds style)
- **New:** Help tab rewritten to match the real commands
- Privacy: `tts_tf2.log` no longer contains what people say in chat (only line lengths, voices and names) and is capped at about 10 MB
- **Hide / Unhide Selected** really hides voices now - from every voice list and from random voices
- Muting or blocking someone cuts their current line off immediately (Windows voices too)
- Admin commands still work for an admin who is muted
- **New:** Mutes (`!mute` / `!unmute`), MUTED panel and automatic spam muting
- **New:** Add/edit/remove games yourself
- **New:** DECtalk auto-switch for DECtalk commands sent with a normal voice
- **New:** no console window; startup errors show in a pop-up
- Spectators (`*SPEC*`) are now matched against blocks, mutes and voices
- Status-command and material-error lines no longer clutter the chat window
- Windows voices read text literally (no SAPI markup tricks like minutes of silence)
- Each queued message keeps its own voice
- Settings are saved safely (no half-written config.json; a backup is kept and used if the config is damaged)
- **✓ Apply** saves everything on the Settings tab; Import/Export keep all settings
- DECtalk volume slider now also applies to profile tests; goes up to 150%
- Old temp files from crashed runs are cleaned up automatically
- Many smaller fixes

---

## Credits

- **Original TF2Speech** - The program this is based on (RIP)
- **DECtalk** - Originally by Digital Equipment Corporation, [preserved on GitHub](https://github.com/dectalk/dectalk) thanks to developer Edward Bruckert sharing the source code
- **Moonbase Alpha** - For keeping DECtalk memes alive
- **VB-Audio** - For VoiceMeeter
- **Sven Co-op ChatSounds** - Inspiration for the soundboard
- **FFmpeg** and **yt-dlp** - Downloaded on demand for the DJ and soundboard
- **Piper** by the Rhasspy project - Free neural voices, downloaded on demand
- **CHIMERA** by Jameson Hodge - The simulated voice that speaks and sings
- **tf2_bot_detector** (pazer) and **TF2Spectator** (id-rotatcepS) - For showing how a program can reach the game's own remote console

---

## Legal

- DECtalk binaries are sourced from the [dectalk GitHub repository](https://github.com/dectalk/dectalk), originally shared by developer Edward Bruckert in 2015
- SAPI5 voices are property of Microsoft and included with Windows; TF2Speech doesn't distribute any voices
- FFmpeg (LGPL), yt-dlp (Unlicense), Piper (MIT) and Piper voices are not distributed with TF2Speech; they are downloaded from their official sources on request
- SAPI 4 (Microsoft) and SAPI 4 voices (Microsoft, Lernout & Hauspie) are not included; TF2Speech's own helper only uses voices already installed on your PC
- 32-bit Windows voices are not included; TF2Speech's own helper only uses voices already installed on your PC, through Windows' speech interface
- TextAloud and voices bought for it are not included; TF2Speech only talks to a copy you installed and licensed yourself, through TextAloud's own automation interface
- CHIMERA (MIT, by Jameson Hodge) is built in as `chimera.exe`, built from its source with our additions. It contains the CMU Pronouncing Dictionary and pinyin data under their own licences (see `THIRD-PARTY-NOTICES.txt`). The tunes that come with the Chimera studio are in the public domain
- This project is not affiliated with Valve or Team Fortress 2

---

## License

MIT License - See [LICENSE](LICENSE) file

---

## Support

Having issues? Open an [Issue](https://github.com/Huskiefluff/Tf2Speech/issues) on GitHub.

Want to contribute? Pull requests welcome!

---

*"Entire team is babies."* 🎤
