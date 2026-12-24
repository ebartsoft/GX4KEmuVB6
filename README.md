# GX4KEmuVB6

**Pure VB6** emulator for the **Amstrad GX4000** console.

GX4KEmuVB6 emulates the Amstrad GX4000 hardware in Visual Basic 6 and wraps it
in the RetroUI v2 application shell. It implements the Z80A CPU, Gate Array,
CRTC type 3, Arnold V ASIC, AY-3-8912 sound chip and cartridge banking, with
remappable controls, save states, screenshots, fullscreen and gamepad support.

> **BIOS/firmware and game ROMs are not included.** The GX4000 needs no BIOS
> or firmware image to boot cartridges. Game images are copyrighted material
> and must be supplied by the user from legally obtained dumps.

## Screenshots

| Panza Kick Boxing | RetroUI Menu |
|---|---|
| ![Panza Kick Boxing](screen1.png) | ![RetroUI Menu](screen2.png) |

| Burnin' Rubber | Tennis Cup 2 |
|---|---|
| ![Burnin' Rubber](screen3.png) | ![Tennis Cup 2](screen4.png) |

## Features

- **Accurate GX4000 hardware emulation**
  - Z80A at 4 MHz with full 16-bit CPC I/O bus, interrupt modes 0/1/2 and
    vectored interrupt handling.
  - Gate Array and CRTC type 3: 50.08 Hz PAL frame timing, dynamic display
    origin, R4 7-bit row-counter overflow, R5 adjust lines, R8 display skew
    and interlace modes, R9 tall character rows, live Status 1/2 fields and
    vertical-rupture field composition.
  - Arnold V ASIC: unlock sequence, RMR2 cartridge/register-page banking,
    32-entry 12-bit RGB palette, 16 hardware sprites (16x16, 1x/2x/4x,
    transparency, priority and border clipping), horizontal/vertical soft
    scroll, extended border, split screen, programmable raster interrupt and
    interrupt vector register.
  - Modes 0, 1, 2 and undocumented mode 3 rendered into a full-height 768x320
    overscan framebuffer and fitted to a 4:3 CRT viewport.
  - Versioned binary save states tied to cartridge CRC, covering CPU, RAM,
    CRTC/ASIC state, DMA, PPI, AY generators and the full framebuffer.
  - PPI/AY input matrix with GX4000 Fire 1/Fire 2, console Pause and host
    Start/Return matrix support.

- **AY-3-8912 audio and DMA sound**
  - Three tone channels, 17-bit noise LFSR, envelope generator and GX4000 hard
    stereo (A left, B centre, C right).
  - Three DMA sound channels with LOAD, PAUSE, REPEAT, LOOP, INT and STOP,
    driving the AY directly.
  - 44.1 kHz stereo `waveOut` playback, volume/mute control and offline WAV
    capture.

- **RetroUI VB6 v2.0.0 in-game shell**
  - Seven-page menu: Main, State, Video, Audio, Input, System and UI.
  - Five save slots, quick save/load, quick reset and auto-resume on exit.
  - Fullscreen, always-on-top, bilinear filtering, **Crop Overscan**
    active-screen scaling (on by default, with crop-derived aspect),
    configurable background colour, mouse pointer auto-hide and window-placement
    memory.
  - **Controller Ports** option (Auto / On / Off) for reversed-port titles such
    as Tennis Cup 2, including its Analog Joystick option.
  - BMP screenshots (768x320), info overlay HUD (Off, Compact, Detailed,
    Clear) and latest-wins on-screen notifications.
  - Copy Media Hash action: copies the MD5 of the loaded, unzipped cartridge
    payload to the clipboard.
  - Thirteen remappable system hotkeys: Pause, Step, Reset, Quick Save,
    Quick Load, Mute, Screenshot, Volume Down, Volume Up, Toggle Info Overlay,
    Menu, Fullscreen and Open Media.
  - Fresh defaults: **Volume 50%**, unmuted, Gamepad Off, Info Overlay Off,
    Overlay Mode Clear.
  - Settings, bindings and window placement persist in `GX4KEmuVB6.ini`.

- **Keyboard and gamepad input**
  - Player 1 follows the RetroUI standard role layout: arrow keys, `X` fire 1,
    `C` fire 2, `Space` console Pause and `Enter` Start/Return.
  - Player 2 has explicit keyboard defaults: `T/G/F/H` directions and `R/V`
    fire 1/fire 2.
  - Independent keyboard and gamepad binding slots per action, with conflict
    handling and full rebinding on the Input page.
  - Optional two `winmm` gamepads (Off by default; enable from
    **System -> Gamepad**): pad 0 controls player 1 and pad 1 controls player 2.
  - Gamepad menu navigation while enabled: D-pad/left stick moves, `A`
    confirms, `B` goes back/closes, `L`/`R` switch tabs.

- **Cartridge formats**
  - `.cpr` RIFF `AMS!` containers with decimal `cb00`-`cb31` 16 KB page chunks,
    including unordered chunks, short/odd chunks and unknown chunks.
  - Raw EPROM-order `.bin` images in 16 KB multiples, up to 512 KB
    (32 pages).
  - `.zip` archives containing a `.cpr` or `.bin` cartridge, with CRC-checked
    extraction.
  - Invalid or truncated cartridges are rejected with clear error messages.

- **Diagnostics**
  - Included headless executable for deterministic frame hashes, scripted
    input, PPM framebuffer dumps, WAV audio capture, RAM dumps, save-state
    round-trip checks, CPU trace comparison and RetroUI snapshot tests.

## Requirements

- Windows with the Visual Basic 6 runtime (`msvbvm60.dll`) to run the included
  executable.
- Microsoft Visual Basic 6.0 with Service Pack 6 to build from source.
- No BIOS or firmware image is required.
- Your own legally obtained cartridge images for use with the emulator.
- Optional `winmm`-compatible gamepad(s).

Settings are stored in `GX4KEmuVB6.ini` beside the executable. Shell save slots
live in `states\`, auto-resume data in `saves\`, and screenshots in
`screenshots\`.

## Running

```text
GX4KEmuVB6.exe "game.zip"
GX4KEmuVB6.exe /noaudio "game.cpr"
GX4KEmuVB6.exe /mute "game.bin"
```

Command-line options:

- First non-option argument: cartridge image to load (`.cpr`, `.bin` or
  `.zip`).
- `/noaudio`: disable audio output.
- `/mute`: start muted.

The emulator opens a window with a **640x400** client area (2x the 320x200
logical screen), fitting the 768x320 overscan framebuffer to a 4:3 viewport.
**Video > Crop Overscan** (On by default; `CropOverscan=1`) crops the emulated
CRT border. The destination aspect is derived from the cropped rectangle
relative to the full buffer, so a 640x200 active area inside the 768x320 4:3
buffer is presented as 16:9 and can fill a widescreen display. Set
`CropOverscan=0` to show the full 768x320 overscan field. Without a cartridge
the window opens straight into the RetroUI menu, where **Open Media** and
**Exit** are available. Closing the window saves an auto-resume state for the
current cartridge when auto-resume is enabled.

## Controls

### Keyboard

| Input | Player 1 | Player 2 |
|---|---|---|
| D-pad | Arrow keys | `T` / `G` / `F` / `H` |
| Fire 1 (primary) | `X` | `R` |
| Fire 2 (secondary) | `C` | `V` |
| Start / Return | `Enter` | - |
| Console Pause | `Space` | - |

Every control can be rebound on the **Input** page. Player 1 directions,
`X`/`C` fire, `Space` console Pause and `Enter` Start/Return use RetroUI's
standard role defaults; Player 2 keeps explicit keyboard defaults. The real
GX4000 has no Return key; the host Start/Return binding is wired to the CPC
matrix row used by OS-wrapper cartridges.

**Input > Controller Ports** selects **Auto**, **On** or **Off** (`PortSwap` in
the INI). Auto swaps Joystick 1 and Joystick 2 for games that expect Player 1
on joystick port 2, including Tennis Cup 2. Tennis Cup 2's **Analog Joystick**
option is also usable with digital controls: Player 2 directions drive the
emulated ADC axes while Player 2 Fire 1/2 still use the digital buttons.

### Gamepad

Gamepad support is **off by default**. Enable it from **System -> Gamepad**.
Pad 0 controls player 1 and pad 1 controls player 2. The default mappings use
RetroUI's normalized gamepad controls:

| Control | Pad 0 / Pad 1 |
|---|---|
| Directions | D-pad / left stick |
| Fire 1 | `A`, `X` or `L` |
| Fire 2 | `B`, `Y` or `R` |

Individual controls and pad slots can be rebound on the **Input** page. While
the RetroUI menu is open and Gamepad is enabled, pad 0 navigates the menu:
D-pad/left stick moves, `A` confirms, `B` goes back/closes, and `L`/`R` switch
tabs.

### Hotkeys

| Key | Action |
|---|---|
| `Esc` | Open/close the RetroUI menu (bindable Menu hotkey) |
| `F1` | Toggle info overlay |
| `F2` | Pause / resume |
| `F3` | Step one frame while paused |
| `F4` | Reset console |
| `F5` / `F6` | Quick save / quick load |
| `F7` | Mute / unmute |
| `F8` / `F9` | Volume up / down (5% steps) |
| `F10` | Open Media |
| `F11` | Toggle fullscreen |
| `F12` | Save BMP screenshot |
| `Alt+Enter` | Fullscreen fallback (fixed) |

All hotkeys can be remapped on the **UI** page. Open Media pauses
emulation/audio while the file dialog is active and resumes on cancel or load.

In-game menu keys: `Up`/`Down` move, `Left`/`Right` change values or tabs,
`Enter`/`Space` activate, `Tab`/`Shift+Tab` change page,
`PgUp`/`PgDn`/`Home`/`End` scroll, and `Esc` goes back or closes.

## Supported Cartridge Formats

- **Amstrad CPR (`.cpr`)**: RIFF container with form type `AMS!`. Chunks
  `cb00` through `cb31` are decimal page numbers and each supplies one 16 KB
  cartridge page. Unordered chunks, short chunks, odd chunk padding, unknown
  chunks and sparse images up to 512 KB (32 pages) are accepted.
- **Raw EPROM image (`.bin`)**: consecutive 16 KB pages in EPROM order; size
  must be a multiple of 16 KB from 16 KB to 512 KB.
- **ZIP archive (`.zip`)**: contains a `.cpr` or `.bin` cartridge. The loader
  prefers an entry matching the archive name, otherwise the first `.cpr` entry
  and then the first `.bin` entry. Entries are CRC-verified during extraction.

## Building from Source

Requirements: Microsoft Visual Basic 6.0 with Service Pack 6.

1. Open `GX4KEmuVB6.vbp` in the Visual Basic 6 IDE.
2. Choose **File -> Make GX4KEmuVB6.exe** and save the executable.
3. For the headless diagnostic executable, open `GX4KEmuVB6_headless.vbp` and
   choose **File -> Make GX4KEmuVB6_headless.exe**.

The projects contain all required modules and form resources. No additional
components or references need to be added.

## Diagnostics

The headless executable exposes deterministic test and diagnostic controls:

```text
GX4KEmuVB6_headless.exe "game.cpr" /frames:600 /out:status.txt
    /ppm:frame.ppm /wav:audio.wav /ramdump:ram.bin
    /press:60:16:5 /statetest
    /oracletrace:trace.txt /steps:200000
    /uitest:outdir
```

- `/press:frame:mask:length` holds a controller mask for a number of frames.
- `/out` writes key=value status fields including frame hash, non-black pixel
  count, cartridge pages/CRC, timing and ASIC/AY diagnostics.
- `/ppm` writes the raw 768x320 32-bit framebuffer as binary P6 PPM.
- `/wav` captures 44.1 kHz stereo 16-bit PCM through the emulator mixer.
- `/ramdump` writes RAM for inspection.
- `/statetest` performs a save-state round trip and compares final hashes,
  line counts and cycle counts.
- `/oracletrace` + `/steps` runs the Z80 in flat-memory test mode and writes a
  per-instruction trace for comparison with the bundled CPU oracle.
- `/uitest:dir` renders the seven RetroUI pages plus capture/OSD snapshots and
  exercises toggles, hotkey/binding capture, conflicts, resets and clamping.

## Project Layout

| File(s) | Purpose |
|---|---|
| `GX4KEmuVB6.vbp`, `GX4KEmuVB6_headless.vbp` | GUI and headless projects |
| `frmMain.frm`, `frmMain.frx` | RetroUI shell form forwarders and per-emulator resources |
| `modMain.bas`, `modEmuAdapter.bas` | Entry point and GX4000 RetroUI adapter (media, state, audio, input, media hash) |
| `modGXZ80.bas` | Z80A CPU core with full CPC I/O hooks and interrupt modes |
| `modGXCart.bas` | CPR parser, raw BIN loader, ZIP extraction and cartridge CRC/media hash |
| `modGXMachine.bas` | Memory bus, cartridge/ASIC paging, PPI/AY bus, I/O decode and scanline frame scheduler |
| `modGXAsic.bas` | Arnold V ASIC: unlock FSM, Gate Array, CRTC registers, RMR2, palette, sprites, scroll/split, interrupts and DMA |
| `modGXVideo.bas` | Modes 0/1/2/3 scanline renderer, border, soft scroll, sprite compositor and 4:3 frame |
| `modGXVideoOut.bas` | 32-bit top-down 768x320 frame DIB for RetroUI presentation and screenshots |
| `modGXAy.bas`, `modGXAudio.bas` | AY-3-8912 emulation, stereo mixer, 44.1 kHz `waveOut` ring, volume/mute and WAV capture |
| `modGXState.bas` | Versioned save-state serialization tied to cartridge CRC |
| `modGXInput.bas` | RetroUI action registration, standard player 1 roles, player 2 keyboard defaults and pad defaults |
| `modGXGlobals.bas`, `modGXUtil.bas` | Shared globals and helpers |
| `modRetroUI.bas`, `modUiIcons.bas`, `modUiFontHex.bas`, `RetroUI.icons` | RetroUI VB6 v2.0.0 shell, UI model, generated icon/font data and icon catalog |
| `modGXHeadless.bas`, `modGXUiTest.bas`, `modUiHost.bas` | Headless diagnostic driver and UI test fixture |
| `CZipFile.cls` | Pure-VB6 ZIP archive reader |

## Credits

- **EBArtSoft@** - project author and VB6 implementation.
- **RetroUI VB6** - MIT-licensed application shell and UI framework.
- **OpenCode + DeepSeek V4.1 Flash 1214** - AI development assistant for
  implementation, refactoring, testing and documentation.
- **superzazu/z80** - Z80 CPU core and trace oracle (MIT).
- **CPCWiki**, **Amstrad Arnold V Specification**, **zx84**, **konCePCja**,
  **Caprice32** and **ChibiAkumas** - GX4000/CPC Plus hardware documentation
  and behavioural references.
- **CZipFile.cls** - reused from the author's VB6 emulator projects.

Amstrad, GX4000 and all game titles are trademarks of their respective owners.
This is an independent preservation and development project, not affiliated
with or endorsed by Amstrad or any rights holder.

## License

GX4KEmuVB6 is distributed under the **GNU General Public License version 3 or later** (`GPL-3.0-or-later`). See [NOTICE.md](NOTICE.md) for attribution and reference details.

BIOS/firmware files and game ROMs are not part of this project and remain the property of their respective copyright owners.

<br/>

> [!IMPORTANT]
> Distributed VB6 executables may appear as viruses; simply let your antivirus
> software remove them and compile the project you need from source.
> Never trust an .EXE from an unknown source.

<br/>

> [!CAUTION]
> This project has not been tested over a sufficiently long period or number
> of game sessions to guarantee a hardware-perfect experience; it was created
> primarily for fun and casual play. If you notice an error, please report it.

<br/>

> [!NOTE]
> This is a fan/educational project, not an official release, and is not
> affiliated with or endorsed by the rights holders. Enjoy.
