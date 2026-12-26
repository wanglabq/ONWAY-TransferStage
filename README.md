# ONWAY-TransferStage

## Features

- **MotionControl**
  - Leverages `MCC4DLL.dll` to drive stepper/servo motors
  - Configurable speed, acceleration, and positioning
  - Live feedback on position and status
- **TempControl**
  - PID-based temperature regulation
  - Auto-tuning and manual setpoint adjustment

## User Interaction

- **Graphical UI**
  - Intuitive dashboards for both motion and temperature modules
  - Real‑time plot temperature vs. time
- **Keyboard Shortcuts**
  - Quick commands for homing, jogging, and setpoint changes
  - Customizable hotkeys
 
For questions, feature requests, or contribution inquiries, please reach out to:  
✉️ pengjiew@illinois.edu

## StageControl (X/Y/Z/R in one window, Universal Control API)

`StageControl/PearlStage.py` controls Pearl's X/Y stage (two SIGMA-KOKI SRC-101A controllers) and the stamp's Z height and R rotation (MCC-4) from one window, all through the Wang Lab Universal Control API (`wanglabq/onway-3-axis-long-range`, branch `feature/transfer-pearl`). It keeps the old program's Z limits (0–17 mm), keyboard shortcuts, status API on port 5000, MQTT and CSV log, and adds the XY plot, Auto Zero and calibrated XY speed control.

Install steps for a new PC: [INSTALL.md](INSTALL.md).

## Recorder (camera + inputs)

`Recorder/PearlRecorder.py` records a transfer: pictures from the Pearl camera at a low rate, and every input made in the stage and temperature windows. Choose the folder, the picture interval (0.5 s to 1 h) and the size, then Start and Stop. It uses StageControl's `.venv`; no extra packages. Its settings are kept in `Recorder/recorder.ini` (not in git).

It only reads from the programs that are already open, so they stay in use as normal:

| From | How | Recorded |
| --- | --- | --- |
| Pearl Camera window (`universal-control`, started with `--share`) | local picture feed, port 8766 | one JPEG per interval |
| `StageControl/PearlStage.py` | `/api/inputs` on its status port, this PC only | steps, holds and releases, typed and double-clicked positions, speeds, Auto Zero, Stop, lock, mirror, keyboard Z, and the stage's own log lines |
| `TempControl_MQTT_LongHistory.py` (unchanged) | `GET /api/data` twice a second, and its settings file | setpoint changes, controller parameters, Configuration changes |

If a program is closed, the others are still recorded, and it is picked up when it opens. The temperature program does not report its inputs, so they are found as changes: Enter without a new value is not recorded, several `+` presses within half a second appear as one change, a setpoint sent from Home Assistant looks the same as one typed in the window, and a setpoint changed on the controller's own panel is not seen.

**Whose recording it is.** Fill in Flake, Project and Device before Start; all are optional. **Photo** takes the flake from the name of its Owl photo, **Device** takes project and device from the device's folder on the drive. *On stamp* is for flakes that hang there already. *Folder* shows the name that comes out. Project and device stay for the next recording, the flakes do not.

**To Box.** Press **Sign in**: Box's own page opens in a private browser window. Sign in, grant access, close that window. While the recorder window stays open, every recording in *Save in* then goes to Box by itself: the pictures while you record, the tables after Stop, and recordings of the pickup program once they are finished. Each one is compared with Box (names and sizes) before it counts as done. Nothing is deleted or replaced there, except newer pages in `Stacks`. Other folders in *Save in* are not touched.

- The sign-in is kept in memory only and ends with **Sign out** or when the window closes. The recorder never sees the password. Every person signs in with their own account, which needs access to the folder.
- Recordings are always written to *Save in* first, so a lost connection costs nothing: the upload goes on later, also after the next sign-in.
- It needs `rclone.exe` ([rclone.org](https://rclone.org/downloads/), tested with 1.76.1, nothing to install) in `Recorder`. Another place, or another folder than `Wang Lab AI/auto2Dtransfer` on Box: `recorder.ini`, section `[Box]`, `rclone` and `folder`.

Each recording is one folder, `<date>_<time> manual pickup <flake> <project> <device>` (another text instead of `manual pickup` goes into *What*; the project is left out if the name gets longer than 80 characters):

- `names.json`: `project`, `device`, `flake`, `flake_photo`, `on_the_stamp`, `device_folder`, `device_step`, in the same form as in the recordings of the pickup program (`wanglabq/auto-transfer`). An empty value means not given. The file is missing if nothing was filled in
- `inputs.csv`: time, seconds since Start, program, kind (`input` = you did it, `message` = what a program reported), axis, action, value, unit, text
- `pictures.csv` and `pictures/`: the time of each picture and its file
- `readings.csv`: position, temperature, setpoint and power whenever they change, at most 4 per second
- `info.json`: settings and totals

Every row also has the position and temperature at that moment. X and Y are in mm with the signs shown in the stage window. Rows are written once a second, so a crash loses about a second. If the folder cannot be written (network drive away, file open in Excel), rows wait in memory and are written later; pictures taken meanwhile are counted as missed.

Test without hardware: `python -m unittest test_record test_box` in `Recorder` (opens the window a few times).
