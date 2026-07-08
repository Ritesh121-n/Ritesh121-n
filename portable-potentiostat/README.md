# Portable Potentiostat — ESP32 + LM324N + CJMCU-2662

A single-quad-op-amp potentiostat/galvanostat covering eight electroanalytical
techniques from one analog front end and one firmware file.

- **Techniques:** CV, LSV, DPV, CA, CP, CC, EIS, Mott–Schottky
- **Hardware:** ESP32 (control/DAQ) + LM324N (electrode control loop,
  transimpedance amp) + CJMCU-2662/LM2662 (switched-capacitor inverter,
  supplies the LM324's −5 V rail so it runs from a true bipolar ±5 V supply)
- **Design doc:** [`docs/schematic.html`](docs/schematic.html) — block
  diagram, full analog front-end schematic, pin tables, BOM, calibration
  procedure, and the technique/serial-command reference.
- **Design manual (Word, ~100 pages):** [`docs/Portable_Potentiostat_Design_Manual.docx`](docs/Portable_Potentiostat_Design_Manual.docx) —
  full engineering write-up: electrochemistry primer, per-stage circuit
  derivations, worked numerical examples, PCB/grounding guidelines, testing
  and validation procedures, troubleshooting, BOM, glossary, and the
  complete firmware listing as an appendix. Generated from
  [`docs/tools/generate_manual.py`](docs/tools/generate_manual.py) (python-docx);
  re-run that script after editing the content to regenerate the .docx.
- **Firmware:** [`firmware/portable_potentiostat.ino`](firmware/portable_potentiostat.ino) —
  single Arduino sketch, serial-command driven (`HELP` for the menu, `CAL`
  to calibrate).
- **Control app:** [`app/potentiostat_app.html`](app/potentiostat_app.html) —
  single-file web app (no install, no dependencies) that connects to the
  instrument over USB, provides parameter forms for all 8 techniques, plots
  results live (voltammograms, transients, Nyquist, Mott–Schottky), exports
  CSV, and includes a hardware-free demo mode.

## Mobile (USB Type-C) operation

The instrument runs from a phone's Type-C port — the phone both powers it
(~150–300 mA, within USB OTG limits) and talks to it:

1. Connect the ESP32's USB port to the phone with a **USB-C OTG cable/adapter**.
2. Open `app/potentiostat_app.html` in **Chrome for Android** (copy the file to
   the phone, or serve it from any static host).
3. Tap **Connect** and pick the USB device. The app carries built-in WebUSB
   drivers for the common ESP32 USB-serial bridges (CP210x, CH340) and for
   native-USB CDC boards (ESP32-S2/S3), configured at 115200 baud with DTR/RTS
   deasserted so the board isn't held in reset.
4. Pick a technique, set parameters, **Run** — data plots live and can be
   exported as CSV. The **Console** panel handles the interactive `CAL` wizard
   and raw commands.

On desktop, the same file uses the Web Serial API in Chrome/Edge. **Demo mode**
simulates the firmware end-to-end (same serial protocol) so the app can be
tried with no hardware attached.

## Quick start

1. Build the analog front end per `docs/schematic.html`.
2. Flash `firmware/portable_potentiostat.ino` to the ESP32 (Arduino core for
   ESP32, no external libraries required).
3. Open a serial terminal at 115200 baud, run `CAL` once to calibrate the
   board, then run any technique, e.g.:
   ```
   CV,-0.5,0.5,-0.5,0.5,0.05,0.005,2
   ```
4. Data streams as CSV, one line per point, ending in `#END`.

## Constraints this design honors

- Exactly three active parts: ESP32, LM324N, CJMCU-2662 (LM2662). No
  external DAC/ADC/analog-switch ICs.
- Potentiostat↔galvanostat switching (for CP) uses a manual DPDT toggle
  (S1), not a chip.
- EIS/Mott–Schottky use a bit-banged software lock-in through the ESP32's
  native DAC/ADC — reliable to roughly 1 kHz, not lab-grade wideband EIS.

See the "Limitations & upgrade path" section of the design doc for what a
non-constrained version of this build would add (MCP4725, ADS1115, CD4066).
