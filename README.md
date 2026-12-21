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
