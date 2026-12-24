# Notices and attribution

GX4KEmuVB6 is an original Visual Basic 6 application assembled for this
workspace. It uses and adapts the following material.

## License

GX4KEmuVB6 is distributed under the **GNU General Public License, version 3 or
(at your option) any later version** (`GPL-3.0-or-later`); the full license
text is in `COPYING.txt`. BIOS/firmware files and game ROMs are not part of
this project and remain the property of their respective copyright owners.
The component notices and documentation references below apply in addition to
the GPL.

## Z80 CPU core and test oracle

`modGXZ80.bas` is the VB6 Z80 core carried over from workspace project
`GGEmuVB6`, itself an algorithmic port of **superzazu/z80**, extended for
16-bit CPC I/O ports, interrupt-acknowledge vectoring and the GX4000 bus.
`tests\reference\z80\` contains the unmodified oracle sources/binary from that
project for development-time trace comparison only (never linked into the
emulator).

```
MIT License

Copyright (c) 2019 Nicolas Allemand

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

Project: https://github.com/superzazu/z80

## Workspace projects (same author)

- `CZipFile.cls` is adapted from the ZIP reader used by the workspace
  `NESEmuVB6` / `GGEmuVB6` projects.
- `modGXAudio.bas` and `modGXVideoOut.bas` adapt the 44.1 kHz `waveOut` ring and
  GDI DIB patterns from workspace projects `GGEmuVB6` and `PCEEmuVB6`
  (`modGXVideoOut.bas` builds the 768x320 top-down frame DIB; the RetroUI v2
  shell owns presentation and screenshots).
- `modRetroUI.bas`, `modUiIcons.bas`, `modUiFontHex.bas` and the external icon
  catalog `RetroUI.icons` are **RetroUI VB6 v2.0.0** from the workspace project
  `RetroUI_VB6`, synced from its canonical release folder (hashes in
  `RetroUI-VERSION.txt`). Do not edit those copies inside this project.
  `modEmuAdapter.bas` and `modMain.bas` are the GX4000 shell adapter/entry
  point; `frmMain.frm` keeps the canonical v2 forwarders, and `modUiHost.bas`
  is the headless-only legacy menu-model fixture. RetroUI's embedded 8x8 font
  glyphs are from "Public Pixel" by GGBotNet (CC0 1.0); icon and menu framework
  attribution follows the canonical RetroUI project. `frmMain.frx` embeds the
  canonical `RetroUI_GX4K.ico` window icon alongside the mouse cursor resource.
- The build-script layout follows `GGEmuVB6` and `PCEEmuVB6`.

## Hardware documentation and behavioural references

The GX4000/CPC Plus ASIC, CRTC type 3, Gate Array, AY-3-8912, PPI and cartridge
format were implemented from documentation and used as behavioural references.
No source code from the projects below is linked into or copied into
`GX4KEmuVB6.exe`.

- **CPCWiki** (https://www.cpcwiki.eu): ASIC, Gate Array, CRTC, AY-3-8912,
  Plus, GX4000, CPR cartridge format, hardware sprites, DMA sound, unlocking
  ASIC, extra CPC Plus hardware information, joystick scanning.
- **Amstrad PLC, "Arnold V" Specification** (Issue 1.4 / 1.5), including the
  revised specification on CPCWiki and CPCTech mirrors: GX4000 hardware
  overview, ASIC palette/sprites/scrolling/priority/DMA semantics.
- **zx84** by damieng (https://github.com/damieng-zx/zx84): machine and
  hardware notes plus gate-array/ASIC behavioural descriptions used to check
  screen geometry, mode decoding, sprite priority/border clipping, scroll,
  split screen, interrupt counter rules and the ASIC unlock sequence. Its
  documented 5-bit classic colour table is the source of `ClassicRgb`.
- **konCePCja** hardware specifications (https://github.com/ikari-pl/konCePCja):
  PPI, PSG, ASIC, memory, CRTC, Gate Array and Z80 device descriptions used as
  design cross-checks.
- **Caprice32** by Ulrich Doewich and contributors
  (https://github.com/ColinPitrat/caprice32, GPL-2.0): read as a reference for
  ASIC register behaviour, DMA sequencer, cartridge loader and sprite
  conventions. Caprice32 is not distributed with and not linked into this
  project.
- **ChibiAkumas** Amstrad CPC / CPC+ tutorial ("Z80 Assembly programming for
  the Amstrad CPC"): hardware sprite coordinate/scaling conventions and
  CPC+ register overview.
- Amstrad 464 Plus / 6128 Plus / GX4000 service-manual material referenced via
  public archives for GX4000 system overview.

## Fonts, icons and test data

- RetroUI menu font: "Public Pixel" by GGBotNet, CC0 1.0 (embedded in the
  canonical RetroUI modules).
- `tests\carts\*` are generated by `tests\make_test_carts.py`; no commercial
  GX4000 cartridges or firmware ROMs are included or required.
