# Installing the Transfer Pearl stage controller on a new PC

`StageControl/PearlStage.py` drives every motorized axis of Pearl from one window:

| Axis | Hardware | Connection |
|---|---|---|
| X, Y | Two SIGMA-KOKI SRC-101A controllers, SGDC10-13 actuators | One USB cable each (FTDI), e.g. COM10 and COM11 |
| Z (stamp height), R (rotation) | Onway GSJ400 / MCC-4 controller | USB-RS232 cable, e.g. COM5 |

All motion goes through the Wang Lab Universal Control API (`wanglabq/onway-3-axis-long-range`, branch `fix/mcc4-hang`). The GUI starts the API's bridge, a Node.js process. The bridge drives X/Y over serial and Z/R through the vendor's `MCC4DLL.dll`, which runs in 32-bit Python.

The window itself holds no motor code: `StageControl/stage_api.py` takes it from `wanglabq/universal-control` (`station-control/station_control/motors/pearl.py`, private too). Clone that next to this repository, or write its folder into `StageControl/universal_control.txt`, one line. Without it the window does not open and says why.

```
PearlStage.py (64-bit Python) ──JSON lines──> node bin/stage-bridge.js ──serial──> SRC-101A X, Y
                                                        └──> py -3.13-32 bin/mcc4-helper.py ──MCC4DLL──> MCC-4 Z, R
```

It replaces `MotionControl/MotionController.bat` for Z/R. **Do not run both at once**: they share COM5 and port 5000.

## 1. Install the software (once per PC)

Run these in PowerShell. `winget` is built into Windows 10/11.

1. **Git**: `winget install Git.Git`
2. **Node.js 24 LTS**: `winget install OpenJS.NodeJS.LTS`, then check with `node --version`. It must be v22 or v24. **Node 26 does not work**: serial replies never arrive on Windows. If `node --version` shows 26, install 24 from <https://nodejs.org/en/download> and put its path in `config.ini` (`[Api] node`).
3. **Python 3.12 or newer, 64-bit**, for the GUI: `winget install Python.Python.3.12`
4. **Python 3.13, 32-bit, with pythonnet**, for MCC4DLL (Pearl's existing PC already has this, as the old `MotionController.bat` uses it):
   - Download "Windows installer (32-bit)" for Python 3.13 from <https://www.python.org/downloads/windows/> and install it (tick "py launcher").
   - `py -3.13-32 -m pip install pythonnet`
   - Check: `py -3.13-32 -c "import clr; print('ok')"`
5. **USB serial driver** (FTDI VCP). Windows Update normally installs it when the cables are plugged in. Otherwise get the VCP driver from <https://ftdichip.com/drivers/vcp-drivers/>. Each controller should then appear in Device Manager under *Ports (COM & LPT)* as "USB Serial Port (COMn)".

## 2. Get the code

Clone both repositories **into the same folder** (the GUI looks for the API next to this repository):

```powershell
cd $HOME\Documents\GitHub
git clone https://github.com/wanglabq/ONWAY-TransferStage.git
git clone -b fix/mcc4-hang https://github.com/wanglabq/onway-3-axis-long-range.git
cd onway-3-axis-long-range
npm install --no-save serialport@13
cd ..\ONWAY-TransferStage\StageControl
py -3.12 -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
```

**Pearl needs the branch `fix/mcc4-hang`**, in use there since 24 December 2026, or `feature/pearl-link`, which contains it and waits longer for a busy PC (not tried on Pearl yet). On `feature/transfer-pearl`, one call of the vendor's DLL that never returns blocks Z and R, Stop included, until the program is restarted; X and Y cannot be moved after their position was lost; and Auto Zero fails if half the stroke is more than 1,000,000 counts. The log says so when the older one is in use. On a PC that has it already, with the stage program closed: `git fetch`, then `git switch fix/mcc4-hang`.

`onway-3-axis-long-range` is private: sign in to GitHub with an account in the wanglabq organization when git asks.

## 3. Configure

Start the program once (step 4), or copy `StageControl/config.example.ini` to `StageControl/config.ini`. Then edit `config.ini`. It is specific to this PC and is not committed.

- `[Hardware] port_x`, `port_y`: the SRC-101A COM ports (Device Manager). To find which is which, move one controller's stage with its front-panel jog, or swap the ports if X and Y come out reversed.
- `[ZR] port`: the MCC-4 COM port (the old `MotionControl/MotionConfig.ini` has it as `com_port`).
- `[Api] node`: the full path to `node.exe` if `node` on PATH is not v22/v24. `api_dir`: only if the API is not cloned next to this repository.
- `[Status] log_root`: where the monthly CSV log goes.
- MQTT (Home Assistant) uses the `[MQTT]` and `[Device]` sections of `MotionControl/MotionConfig.ini`, unless `config.ini` has its own `[MQTT]`. Keep broker credentials out of new files.
- **On any PC that is not Pearl's, add `[MQTT]` with `enabled = false` to `config.ini`.** Otherwise it publishes its readings to Pearl's Home Assistant topics with Pearl's client id.
- Anything set to `SIM` (e.g. `port_x = SIM`, `[ZR] port = SIM`) uses the API's simulated controller, so the program can be tried with no hardware.

## 4. Run

Double-click `StageControl/PearlStage.bat`, or run `.venv\Scripts\python PearlStage.py` from `StageControl`.

First time on a stage:

1. **Auto Zero (X/Y).** Clear the XY stage first. Each axis drives to its origin end, then to its + end, then back to the middle and sets 0 there, about 2 minutes per axis. The strip at the top is orange while it runs, green when it has finished and red if it was stopped. Afterwards moves stay 0.3 mm inside the measured ends (`limit_margin_mm`). The limits are saved in `config.ini`. Run Auto Zero again after anything drives a stage into an end (for example the controller's own jog keys), because hitting an end shifts the coordinate by 25–170 µm.

   The position is kept across restarts of the program (`StageControl/xy_position.json`, written whenever X/Y are at rest). At the next start the program reads the controllers' counters and continues from there; the log shows `[POSITION] X restored`. If the controllers were switched off or moved by more than about 0.1 mm while the program was closed, or it was killed during a move, the position is no longer confirmed: the readout shows the last recorded position with a red `?`. X/Y can still be moved, but without travel limits, so watch the stage. Holding an arrow runs until release or until the controller feels the end of travel (Speed 0.25 mm/s or more); steps and typed positions go 1 mm at most, because the controller may not notice the end during those. Auto Zero restores the position and the limits. It cannot see an actuator being plugged, unplugged or turned by hand: run Auto Zero yourself after that.

   **Auto Zero also measures the edges.** The distance per count depends on the speed level, the load and the direction, so the bench table alone puts the same place at a different reading at each speed. X and Y drive together from end to end and back at each fast Speed box (0.5, 0.75 and 1 mm/s), then once to the middle, about 3 minutes; Stop ends it and leaves the old scale. The travel is known (17.5 mm, SGDC10-13), so the counts give the real distance per count of each level and direction. It is used at once, no restart is needed. The result is in `StageControl/xy_edges.json` (this PC only); delete that file to go back to the bench table, and run Auto Zero after that. The measured levels and level 24 (about 0.2 mm/s, scale `pulse_mm_x` / `pulse_mm_y`) are offered. A result is refused, and the old scale kept, if a level is more than 10 % above or 20 % below the bench table. Expect 2-4 % error over a long move, because the count itself varies that much between runs: `limit_margin_mm = 0.5` is safer than 0.3.
2. **Z/R.** The MCC-4 keeps no position across power cycles: Z and R read 0 at power-on. As with the old program, switch the controller on with Z at its lowest position, because Z is limited to 0–17 mm (`[ZR] z_limits`).
3. Check the readouts and a small step on each axis before a transfer.

Controls:
The window looks like the Transfer Star control panel (`ui_theme.py` holds the colours, fonts and button styles). Each card has a `?` with its help.
- **Global:** Auto Zero, mm / µm, Hold to jog (off = every press is one step), Position Unlock / Lock (Lock stops everything and blocks moves), and Stop All, which stops every axis and always works.
- **X / Y:** type a Position and press Enter to go there (it asks first), click `-` / `+` or the arrows to step by that axis' Relative value, or hold them to move until release. Double-click the plot to go there. X and Y share one speed: use the Speed boxes, or type a speed and press Enter; each axis shows the real speed of its closest controller level.
- **Mirror X / Y:** reverse that axis in the position, the plot and the arrows. Remembered in `config.ini`. The status API and MQTT keep the motor's own sign.
- **Z and R:** Position + Enter, Up / Down or `-` / `+` (click = step, hold = move), Speed and Acc (Enter, then confirm), Stop, Go to 0, Defaults (the `[ZR]` speeds).
- **Keyboard Z (global, works while the microscope software has focus):** the same keys as the old program. Click `?` in the window for the list (Ctrl+Up/Down, Ctrl+. / Ctrl+, , Alt+NumLock combinations).
- **Status API:** `http://<pc>:5000/api/status` returns `x/y/z/r_position` and `z/r_velocity`, `z/r_acceleration`. The same values go to MQTT, at least every 5 s. An axis that is not connected or cannot be read is `null` (unknown in Home Assistant).
- **Remote steps** (this PC only, for flake search, alignment and pickup): `GET /api/v1/status` and
  `POST /api/v1/command/axis/rel` with `{"axis": "X", "delta": 0.5}` (mm as shown, R in degrees), `axis/abs` with
  `position`, `stop_all`; same paths as the Transfer Star API. Every POST needs the header `X-Universal-Control: 1`.
  X and Y move only while **Remote X/Y** is on in the window, Z and R only while **Remote Z/R** is on. One axis at a
  time, inside the travel limits. One step is at most 3 mm (X, Y), 2 degrees (R), 0.05 mm up or 0.01 mm down (Z).
  `xy/speed` with `{"speed": 0.5}` (mm/s) sets the speed of X and Y as the Speed boxes do, while Remote X/Y is on and both
  rest; `xy_speed` in the status shows it (`set` is `null` if a controller did not take it) and the possible `range`.
  X and Y also need a confirmed position. Lock and every Stop button switch both off; `stop_all` leaves them on.
  A step asked for while a reading is late waits for it, up to 3 s, and is dropped (503) if none comes.
  In the status, `read_at` is the Unix time at which the controllers last answered, and `auto_zero` is `running`, `done`,
  `stopped`, `needed`, `ok` (not needed) or `off` (X and Y not connected). `stops` counts every Stop: a step asked for before one is refused, and a program should end its run when
  the number changes. `z_run` changes at every start and when the Z/R controller restarts, its readout jumps (three reads in a row; a single wrong answer is thrown away and logged) or it was lost: Remote Z/R goes off, and heights noted before are void. Lost means that it reconnected
  or could not be read for 2 s. **Exception:** `z_run` and Remote Z/R stay as they are if Z and R read exactly the same as before
  five times in a row, were not both 0, nothing was moving or was moved (a step that was refused before it reached the controller does not count), and nobody pressed Stop or Lock or let go of a button since the last good read, all within
  5 minutes. Until that is certain `ok` is false and every remote step is refused, so a program can wait for `ok` and compare `z_run`. It
  must not send `stop_all` meanwhile: that counts as a Stop. A position is `null` and `ok` false while an
  axis cannot be read or did not connect; no axis takes a step then (`[ZR] enabled = false` if there is none). `stop_all` answers 502 with `error` when a Stop was not confirmed: use Stop All in the window.

## 5. Check the installation without hardware (optional)

```powershell
cd $HOME\Documents\GitHub\onway-3-axis-long-range
$env:PYTHON = "py"; npm test
```

All tests should pass. They use simulated controllers and a stand-in for MCC4DLL. `python StageControl\test_remote.py` in this repository does the same for the window (a few minutes; it opens windows, nothing real moves).

## Troubleshooting

| Message | Cause / fix |
|---|---|
| `Node 26... breaks serial reads` | Install Node 24 and set `[Api] node` to it. |
| `Could not open Z/R: MCC-4 helper could not start with "py -3.13-32"` | 32-bit Python 3.13 or pythonnet missing (step 1.4), or set `[ZR] python` / `python_args` to the Python you have. |
| `MCC-4 did not answer on COM5` | Wrong port, controller off, or the old MotionControl program still running. |
| `Could not open X: ...` / no reply | Wrong COM port or the controller is off. Power-cycle the SRC-101A and replug its USB cable. A flashing STOP LED needs a power cycle. |
| `no travel limits yet - run Auto Zero first` | New PC or limits cleared: run Auto Zero. |
| `X, Y: last recorded position, not confirmed` | The controller's counter or speed no longer matches what was saved (switched off, moved with its own keys, program killed during a move), or this is the first start with this version. Clear the stage and run Auto Zero. If it comes back at every start, the API clone is older than this program: update it. |
| `MCC-4 did not answer ... reconnecting`, `Z: reconnected` | The Z/R controller stopped answering, which can happen after many quick moves. The program reconnects by itself in a few seconds, stops Z and R, and drops moves asked for meanwhile. **Until it says reconnected, Z may still be moving and Stop cannot reach it.** Check the height before going on. |
| `target is outside the travel limits` | The move would pass the limits; it was not sent. |
| `the controller did not start the move` | The axis may be at its end, or something is in the way. Look at the stage, then run Auto Zero. |
| `The edges of X and Y are not measured`, `xy_edges.json not used` | The bench table is in use: distances and limits can be off by 10 % or more at some speeds. Run Auto Zero when the stage is clear. |
| `[MQTT] stopped: another program is connected with client id ...` | Another program (usually the old MotionControl) uses the same MQTT client id; the broker allows one. Close it and restart this program. On a non-Pearl PC set `[MQTT] enabled = false`. |
| Status API not started | Port 5000 is in use (old program running?) or set `[Status] api_port`. |

## Distance scale

The SRC-101A counts drive steps, not distance, and the distance per count depends on the load. `pulse_mm_x` and `pulse_mm_y` in `config.ini` (`[Motion]`) give the mm per count at speed level 24 for each axis. If the stage moves less or more than the window shows, multiply the axis' value by real distance / shown distance and restart the program. The travel limits and the saved position are in counts, so they stay valid.

Once Auto Zero has measured the edges, `xy_edges.json` replaces the table below for the fast levels. One value for all levels cannot be right on a mounted stage: the load changes the slow levels by more than 10 % and the fast ones hardly.

With the actuators mounted on Pearl (2026-12-22) Auto Zero counted 1,936,800 (X) and 1,965,600 (Y) over the 17.5 mm rated travel: 0.0000090355 and 0.0000089031 mm per count, against 0.00001 on the bench.

## Speed calibration

`StageControl/speed_calibration.json` holds, for each X/Y speed level, the distance per controller count and the real speed. It was measured on 2026-12-21 on Pearl's own X/Y stage (its two SGDC10-13 actuators and SRC-101A controllers, tested on a bench PC before mounting). If an actuator or controller is replaced, re-measure it; until then, deleting the file runs every X/Y move at speed level 24 (10 nm/count).
