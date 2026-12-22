# chimera.exe (CHIMERA vocal synth)

TF2Speech's `[Chimera]` voices and the 🎤 Chimera window use **CHIMERA** by Jameson Hodge
(https://github.com/jamesondh/chimera-vocal-synth, MIT licence - see `LICENSE` here), a physical model of a human
voice: lungs, vocal folds and a moving vocal tract. Nothing is sampled or trained; every sound is simulated.

`src/chimera.exe` is CHIMERA's command line (`crates/chimera-cli`) built from upstream commit
`b2e681c3b48f18f7c9ed67e2bd08e8f8539f8160` (2026-12-21) with `local-changes.patch`:

| Change | Why |
|---|---|
| The CMU and Mandarin dictionaries are built into the exe (`include_bytes!`) | it runs from any folder, without the source tree |
| `render say <in.json> <out>` | speech with a chosen body, pitch (`f0`), speed (`rate`), pitch movement (`accent`, 0 = flat) and voice colour (`source`: breathiness, roughness, fry, tension, pressure, voiced, drift, brightness) - the TTS voices |
| `render say`: `"hold": [[word, where 0..1, seconds, "v"\|"c"], ...]` | stretched chat words ("guuuuuys", "nooooo", "yesssss") are said with the stretched sound held, as DECtalk does; a held diphthong holds its first vowel and glides off at the end |
| `render say`: `"rise"` (a number, e.g. 1.8) | a question's last vowel starts just under the voice's pitch and climbs to that multiple of it, inside the vowel (the engine alone sets a flat 1.35 on that vowel, which is barely heard as a rise). New option `question_rise` in the phrase planner; without `"rise"` the output is bit-for-bit what it was. |
| `known <word>...` | which words the dictionary has (a JSON list): tells "cooool" (cool) from "nooooo" (no), "reallllly" (really) from "realy" |
| Bodies with anatomy tweaks: `male:scale=1.2,pharynx=1.1,fold=1.4,open=-0.05,tongue=..,lips=..` | bigger / smaller / character voices |
| `render notes`: `"pressure"` / `"tension"` in the melody file | sung character voices |
| `render notes`: `"source"` (breathiness, roughness, fry, drift, brightness, vibratoRate) | a song can sing one phrase softly and the next pressed |
| `render notes`: `"ring"` 0..1 (the epilarynx narrowed; the web app's Ring is 0.85) | the singer's formant near 3 kHz: the lead cuts through a band (+5 dB at 2.4-3.4 kHz on the male voice, less hiss) |
| `render creature-notes <creature> <in.json> <out>` + `CreatureVoice::snap_param` | the animals (seal, songbird, alligator, elephant) played as in-tune synth instruments |
| `render say`: `"words": {"uber": "UW1 B ER0", ...}` | the caller's own vocabulary (ARPAbet), over the dictionary's: TF2Speech's game words |
| English reading (`phonetics/english.rs`): a word's reading from its neighbours; unknown words as a dictionary word with an ending or two dictionary words joined; the vowel of "port, four, store" before r as a plain [o]; little words in full where English keeps them ("over there", "that" pointing at something) | "that was close" / "close the door"; "headshots", "stickybomb"; "store" was heard as "star"; "over there" was heard as "over thur" |
| Tuning settings (`side.rs`, `baked_knobs.txt`): /w/'s targets and release, /l/'s tongue body (let go inside the /l/), rounded lips for /ʃ ʒ tʃ dʒ/, the channel's own noise for /θ/, a tip stop after /θ ð/ closing 30 ms later, a wider pitch range, the voice returning sooner after /s ʃ/ before a weak vowel, the folds of /f θ s ʃ/ opening once the channel is narrow (no [h] before the hiss), a voiceless stop before another consonant held by the glottis (no hiss as it closes), the soft walls tensing gradually (no click, no 750 Hz tone), a shorter tap, vowel variants for the female and child bodies fitted to real speakers' running speech | each was measured against the TSP recordings of real speakers (see the author's `compare tsp`) and checked by ear; with `CHIMERA_X_PLAIN=1` in the environment the engine speaks as its author has it |
| `compare tsp` on Windows (`compare/tsp.rs`) | the author's judge against 23 real speakers starts its aligner in a way Windows accepts; nothing else in the judge changes |
| Measuring commands: `phones "<text>"`, `timed "<text>" <body> <out> [tracks.json]`, `calibrate show <ipa,...>` | print the sounds chosen, their times, and every articulator 500 times a second |

## Building

1. Install Rust (stable, MSVC) and the Visual Studio Build Tools.
2. `git clone https://github.com/jamesondh/chimera-vocal-synth && cd chimera-vocal-synth`
3. `git checkout b2e681c3b48f18f7c9ed67e2bd08e8f8539f8160`
4. `git apply ..\tools\chimera\local-changes.patch`
5. `set CHIMERA_BAKE=1` (bash: `export CHIMERA_BAKE=1`), so the tuning in `crates/chimera/src/baked_knobs.txt` becomes the exe's defaults, then `cargo build --release -p chimera-cli`
6. Copy `target\release\chimera.exe` to TF2Speech's `src\`.

`src/chimera_beat/` holds CHIMERA's own beatbox one-shots (kick B, snare K, hat t, open hat tss, hum m, clap Pf),
rendered with `chimera render beatbox`; each hit lands 0.25 s into its file.
