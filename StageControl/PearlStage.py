"""
Transfer Pearl stage controller.

One window for every motorized axis of the Pearl transfer stage:
  * X / Y  - two SIGMA-KOKI SRC-101A controllers (SGDC10-13 actuators)
  * Z      - stamp height, Onway GSJ400 / MCC-4 controller (channel 1)
  * R      - rotation, same controller (channel 0)

All hardware access goes through the Wang Lab Universal Control API
(wanglabq/onway-3-axis-long-range, branch feature/transfer-pearl) and its
JSON-lines bridge (bin/stage-bridge.js). The bridge drives X/Y through
Src101aController and Z/R through Mcc4Controller, which runs the vendor's
MCC4DLL.dll in 32-bit Python (bin/mcc4-helper.py). Every move is checked
against the travel limits by the API.

Kept from the old MotionControl.py: Z limits 0-17 mm, global keyboard
shortcuts for Z, the status API on port 5000 (/api/status), MQTT to Home
Assistant, and the monthly CSV log.

See INSTALL.md in the repository root.
"""
import os, math, time, json, csv, queue, threading, configparser
from tkinter import messagebox
import customtkinter as ctk
from stage_api import StageApi, StageError, find_node

import matplotlib
matplotlib.use("TkAgg")
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from PIL import Image

try:  # optional extras: the stage works without them
    import keyboard
except Exception:  # pragma: no cover
    keyboard = None
try:
    from flask import Flask, jsonify
except Exception:  # pragma: no cover
    Flask = None
try:
    import paho.mqtt.client as mqtt
except Exception:  # pragma: no cover
    mqtt = None

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REPO_DIR = os.path.dirname(BASE_DIR)
CONFIG_PATH = os.path.join(BASE_DIR, "config.ini")

# ---------------------------------------------------------------------------
# X / Y (SRC-101A)
# ---------------------------------------------------------------------------
# Press-and-hold on an arrow: move toward the travel limit until release.
HOLD_PULSES = 10**9          # the API clips a hold to the limit
TAP_MS = 400                 # shorter press = one step, longer = hold
DEFAULT_PLOT_RANGE_MM = 8.75  # before Auto Zero: half the SGDC10-13's 17.5 mm travel
# 10 nm per count at speed level 24 (SGDC10-13, 0.5 mm lead; measured on Pearl's X/Y stage).
DEFAULT_PULSE_MM = 0.00001
UNITS = {"mm": (1.0, "{:+.4f}"), "\u00b5m": (1000.0, "{:+.2f}")}
POLL_INTERVAL_S = 0.1
# The SRC-101A has no position feedback; the distance per count depends on the
# speed level. speed_calibration.json gives each level's scale and speed so the
# API can track the position at any level. Without it every move runs at level 24.
MOVE_SPEED = 24
AUTO_ZERO_SPEED = MOVE_SPEED
SPEED_CAL_FILE = "speed_calibration.json"
# The controllers keep only their raw counter, so the position tracked across
# speed levels is saved here whenever X/Y are idle and handed back to the API at
# the next start. The API checks it against the controllers; if they were moved
# or switched off meanwhile, X/Y moves are refused until Auto Zero.
XY_POSITION_PATH = os.path.join(BASE_DIR, "xy_position.json")
# Controller counts the counter may have shifted while the program was closed
# (0.1 mm at level 24). Shifts up to 0.05 mm were seen with nothing connected.
# Such a shift is followed; a larger one needs Auto Zero.
XY_RESUME_TOLERANCE = 10_000
# After Auto Zero, moves stay this far inside the measured stroke ends. 0.3 mm
# covers the end-stop overcount Auto Zero leaves (25-170 um) and the ~1-2 %
# open-loop error of long moves. Touching an end shifts the coordinate.
DEFAULT_LIMIT_MARGIN_MM = 0.3

# ---------------------------------------------------------------------------
# Z / R (MCC-4)
# ---------------------------------------------------------------------------
ZR_PULSES_PER_UNIT = 10000   # API pulses per mm (Z) or degree (R): 0.1 um
ZR_AXES = ("Z", "R")
ZR_UNIT = {"Z": "mm", "R": "\u00b0"}
DEFAULT_API_DIR = os.path.join(os.path.dirname(REPO_DIR), "onway-3-axis-long-range")


def _parse_pair(text, cast=int):
    """'lo,hi' -> [lo, hi] (lo < hi), or None."""
    try:
        lo, hi = (cast(v) for v in str(text).split(","))
        return [lo, hi] if lo < hi else None
    except Exception:
        return None


def _jog_slow(value, default):
    return value if value and value > 0 else default


def _positive(value):
    return value if value is not None and math.isfinite(value) and value > 0 else None


def _resolve(path: str) -> str:
    return path if not path or os.path.isabs(path) else os.path.normpath(os.path.join(BASE_DIR, path))


def load_config(path: str) -> dict:
    cfg = configparser.ConfigParser()
    if not cfg.read(path, encoding="utf-8"):
        example = os.path.join(BASE_DIR, "config.example.ini")
        cfg.read(example, encoding="utf-8")
        with open(path, "w", encoding="utf-8") as f:
            cfg.write(f)

    def get(section, key, default, cast=str):
        try:
            return cast(cfg.get(section, key))
        except Exception:
            return default

    def flag(section, key, default):
        try:
            return cfg.getboolean(section, key)
        except Exception:
            return default

    plot_range_mm = get("Motion", "plot_range_mm", None, float)
    if plot_range_mm is not None and not (math.isfinite(plot_range_mm) and plot_range_mm > 0):
        plot_range_mm = None
    use_axes = 1 if get("Axes", "use_axes", 2, int) == 1 else 2
    single = "Y" if get("Axes", "single_axis", "X").strip().upper() == "Y" else "X"

    zr = {}
    for ax, lo_hi, speed, accel, jog in (("Z", "0,17", 0.1, 0.5, "0.5,0.1"), ("R", "-360,360", 0.5, 0.5, "1.0,0.2")):
        k = ax.lower()
        zr[ax] = dict(
            index=get("ZR", f"{k}_index", 1 if ax == "Z" else 0, int),
            limits=_parse_pair(get("ZR", f"{k}_limits", lo_hi), float) or _parse_pair(lo_hi, float),
            speed=get("ZR", f"{k}_speed", speed, float),
            accel=get("ZR", f"{k}_accel", accel, float),
            jog_slow=_jog_slow(get("ZR", f"{k}_jog_slow", None, float), float(jog.split(",")[1])),
        )
    return dict(
        use_axes=use_axes, single_axis=single,
        port_x=get("Hardware", "port_x", "COM10").strip(),
        port_y=get("Hardware", "port_y", "COM11").strip(),
        pulse_mm={ax: _positive(get("Motion", f"pulse_mm_{ax.lower()}", None, float))
                  or _positive(get("Motion", "pulse_mm", None, float)) or DEFAULT_PULSE_MM for ax in ("X", "Y")},
        speed_mm_s=get("Motion", "speed_mm_s", None, float),
        plot_range_mm=plot_range_mm,
        limit_margin_mm=max(0.0, get("Motion", "limit_margin_mm", DEFAULT_LIMIT_MARGIN_MM, float)),
        minus_end_pulses_x=get("Motion", "minus_end_pulses_x", None, int),
        minus_end_pulses_y=get("Motion", "minus_end_pulses_y", None, int),
        limits_x=_parse_pair(get("Motion", "limits_x", "")),
        limits_y=_parse_pair(get("Motion", "limits_y", "")),
        mirror={"X": flag("Display", "mirror_x", False), "Y": flag("Display", "mirror_y", True)},
        units=get("Display", "units", "um").strip().replace("um", "\u00b5m"),
        zr_enabled=flag("ZR", "enabled", True),
        zr_port=get("ZR", "port", "COM5").strip(),
        zr_dll=_resolve(get("ZR", "dll", "../MotionControl/MCC4DLL.dll").strip()),
        zr_python=get("ZR", "python", "py").strip(),
        zr_python_args=get("ZR", "python_args", "-3.13-32").split(),
        zr=zr,
        keyboard=flag("Keyboard", "enabled", True),
        api_enabled=flag("Status", "api_enabled", True),
        api_port=get("Status", "api_port", 5000, int),
        save_log=flag("Status", "save_log", True),
        log_root=get("Status", "log_root", os.path.join(BASE_DIR, "logs")).strip(),
        title=get("Status", "title", "ONWAY TRANSFER PEARL STAGE CONTROLLER"),
        icon=_resolve(get("Status", "icon", "../MotionControl/game.ico").strip()),
        mqtt_config=_resolve(get("Status", "mqtt_config", "../MotionControl/MotionConfig.ini").strip()),
        node=get("Api", "node", "").strip(),
        api_dir=_resolve(get("Api", "api_dir", DEFAULT_API_DIR).strip() or DEFAULT_API_DIR),
    )


def load_mqtt_settings(cfg_path: str, fallback_path: str):
    """[MQTT] and [Device] from config.ini, else from the old MotionConfig.ini
    (so the broker credentials stay in one, untracked-by-intent place)."""
    for path in (cfg_path, fallback_path):
        c = configparser.ConfigParser()
        if not path or not c.read(path, encoding="utf-8") or not c.has_section("MQTT"):
            continue
        m = c["MQTT"]
        if not m.getboolean("enabled", fallback=False):
            return None
        d = c["Device"] if c.has_section("Device") else {}
        topic = m.get("topic", "fab/onway_transfer_pearl/motion_control/data").strip().rstrip("/")
        return dict(
            host=m.get("host", "").strip(), port=m.getint("port", fallback=1883),
            topic=topic, history_topic=m.get("history_topic", "").strip().rstrip("/"),
            username=m.get("username", "").strip(), password=m.get("password", ""),
            client_id=m.get("client_id", "Transfer_Pearl_Motion_Control").strip(),
            discovery_prefix=m.get("discovery_prefix", "homeassistant").strip().rstrip("/"),
            qos=m.getint("qos", fallback=0), retain=m.getboolean("retain", fallback=True),
            device=dict(identifiers=[d.get("identifiers", "onway_transfer_stage_pearl")],
                        name=d.get("name", "Onway_Transfer_Pearl"),
                        manufacturer=d.get("manufacturer", "ONWAY"), model=d.get("model", "MCC-4")),
        )
    return None


def load_speed_calibration(path: str):
    """{"x": {level: {"scale", "speed"}}, "y": ...} from speed_calibration.json, or None."""
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        axes = {ax: {int(l): {"scale": float(e["scale"]), "speed": float(e["speed"])}
                     for l, e in table.items()}
                for ax, table in data["axes"].items()}
        for table in axes.values():
            if abs(table[MOVE_SPEED]["scale"] - 1.0) > 1e-9:
                raise ValueError(f"level {MOVE_SPEED} must have scale 1")
        return axes
    except FileNotFoundError:
        return None


def load_xy_position(path: str) -> dict:
    """{"X": {"port", "raw", "pos", "level"}, "Y": ...}; {} if missing or unreadable."""
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return {ax: data[ax] for ax in ("X", "Y") if isinstance(data.get(ax), dict)}
    except Exception:
        return {}


def save_xy_position(path: str, data: dict) -> None:
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f)
    os.replace(tmp, path)


def save_config_value(path: str, section: str, key: str, value: str) -> None:
    """Update one value in config.ini, keeping the others."""
    try:
        cfg = configparser.ConfigParser()
        cfg.read(path, encoding="utf-8")
        if not cfg.has_section(section):
            cfg.add_section(section)
        cfg.set(section, key, value)
        with open(path, "w", encoding="utf-8") as f:
            cfg.write(f)
    except Exception:
        pass


class MqttPublisher:
    """Telemetry + Home Assistant discovery, as the old MotionControl.py did."""
    FIELDS = (("x", "position", "mm"), ("y", "position", "mm"), ("z", "position", "mm"),
              ("r", "position", "\u00b0"), ("z", "velocity", "mm/s"), ("z", "acceleration", "mm/s\u00b2"),
              ("r", "velocity", "\u00b0/s"), ("r", "acceleration", "\u00b0/s\u00b2"))

    # The broker allows one connection per client id: a second program with the
    # same id (e.g. the old MotionControl still running) knocks this one off and
    # both reconnect every second or two. That many connects in this window
    # means a clash, and this program steps back.
    CLASH_CONNECTS, CLASH_WINDOW_S = 4, 30.0

    def __init__(self, s: dict, log):
        self.s, self.log = s, log
        self.availability = f"{s['topic']}/availability"
        self.connected = None          # None = never connected yet
        self._connects = []
        self._gave_up = False
        if hasattr(mqtt, "CallbackAPIVersion"):
            self.client = mqtt.Client(mqtt.CallbackAPIVersion.VERSION2, client_id=s["client_id"])
        else:
            self.client = mqtt.Client(client_id=s["client_id"])
        if s["username"]:
            self.client.username_pw_set(s["username"], s["password"])
        self.client.will_set(self.availability, payload="offline", qos=s["qos"], retain=True)
        self.client.on_connect = self._on_connect
        self.client.on_disconnect = self._on_disconnect
        self.client.connect_async(s["host"], s["port"])
        self.client.loop_start()

    def _on_disconnect(self, client, userdata, *args):
        # Log a change of state only: one line per drop, none per retry, and
        # repeated drops within CLASH_WINDOW_S count as one.
        now = time.monotonic()
        if self.connected and not self._gave_up:
            self._quiet = now - getattr(self, "_last_drop", -1e9) < self.CLASH_WINDOW_S
            if not self._quiet:
                self.log("[MQTT] disconnected; reconnecting in the background")
            self._last_drop = now
        self.connected = False

    def _clash(self) -> bool:
        now = time.monotonic()
        self._connects = [t for t in self._connects if now - t < self.CLASH_WINDOW_S] + [now]
        return len(self._connects) >= self.CLASH_CONNECTS

    def _give_up(self, client):
        self._gave_up = True
        self.log(f"[MQTT] stopped: another program is connected with client id "
                 f"'{self.s['client_id']}' (the old MotionControl?) and the broker keeps "
                 f"switching between the two. Close the other program and restart this one, "
                 f"or set [MQTT] enabled = false in config.ini on a PC that is not Pearl's.")
        # A clean DISCONNECT: the broker drops the will, so the other program's
        # "online" stays, and the background loop ends instead of reconnecting.
        client.disconnect()

    def _on_connect(self, client, userdata, flags, rc, *_):
        if self._gave_up:
            client.disconnect()
            return
        rc = getattr(rc, "value", rc)
        if rc == 0:
            if self.connected is not None and self._clash():
                self._give_up(client)
                return
            if self.connected is None:
                self.log(f"[MQTT] connected to {self.s['host']}")
            elif not self.connected and not getattr(self, "_quiet", False):
                self.log("[MQTT] reconnected")
            self.connected = True
            client.publish(self.availability, "online", qos=self.s["qos"], retain=True)
            for axis, key, unit in self.FIELDS:
                uid = f"{self.s['device']['identifiers'][0]}_{axis}_{key}"
                payload = {
                    "name": f"{axis.upper()}_{key}", "state_topic": self.s["topic"],
                    "value_template": f"{{{{ value_json.{axis}_{key} }}}}", "unique_id": uid,
                    "unit_of_measurement": unit, "state_class": "measurement",
                    "availability_topic": self.availability, "payload_available": "online",
                    "payload_not_available": "offline", "device": self.s["device"],
                }
                client.publish(f"{self.s['discovery_prefix']}/sensor/{uid}/config",
                               json.dumps(payload, ensure_ascii=False), qos=self.s["qos"], retain=True)
        else:
            if self.connected is not False or getattr(self, "_last_rc", None) != rc:
                self.log(f"[MQTT] connect refused ({rc}); retrying in the background")
            self._last_rc = rc
            self.connected = False

    def publish(self, state: dict):
        if self._gave_up:
            return
        text = json.dumps(state, ensure_ascii=False)
        self.client.publish(self.s["topic"], text, qos=self.s["qos"], retain=self.s["retain"])
        if self.s["history_topic"]:
            self.client.publish(self.s["history_topic"], text, qos=self.s["qos"], retain=False)

    def stop(self):
        if self._gave_up:   # the topics belong to the other program now
            return
        try:
            self.client.publish(self.availability, "offline", qos=self.s["qos"], retain=True)
            self.client.loop_stop()
            self.client.disconnect()
        except Exception:
            pass


class PearlStageGUI(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.cfg = load_config(CONFIG_PATH)
        self._resend_speed = set()
        try:
            self.levels = load_speed_calibration(os.path.join(BASE_DIR, SPEED_CAL_FILE))
        except Exception as e:  # a broken file must not hide the stages: fall back to level 24
            self.levels = None
            self._cal_problem = f"{SPEED_CAL_FILE} ignored ({e}); speed fixed at level {MOVE_SPEED}."
        self.speed_mm = self.cfg["speed_mm_s"]
        self.speed_range = None
        self._applied = {}
        self.pulse_mm = self.cfg["pulse_mm"]        # {"X": mm per level-24 count, "Y": ...}
        self.unit = ctk.StringVar(value=self.cfg["units"] if self.cfg["units"] in UNITS else "mm")
        self.active = {
            "X": self.cfg["use_axes"] == 2 or self.cfg["single_axis"] == "X",
            "Y": self.cfg["use_axes"] == 2 or self.cfg["single_axis"] == "Y",
            "Z": self.cfg["zr_enabled"], "R": self.cfg["zr_enabled"],
        }
        self._range_dirty = False
        self.EXTENT = (-DEFAULT_PLOT_RANGE_MM, DEFAULT_PLOT_RANGE_MM) * 2
        self._status_msg = ""
        self._log_lines = queue.Queue()
        self._pos_pulse = {"X": 0, "Y": 0, "Z": 0, "R": 0}
        self._busy = {"X": False, "Y": False, "Z": False, "R": False}
        self._motion = {"Z": {}, "R": {}}      # MCC-4 speed / accel parameters
        self._zr_gui_move = {"Z": False, "R": False}
        self.conn = {"X": False, "Y": False, "Z": False, "R": False}
        self._xy_lock = threading.Lock()
        self._xy_saved = load_xy_position(XY_POSITION_PATH)
        self._xy_save_failed = False
        self._xy_known = {"X": False, "Y": False}   # the API vouches for the position
        self._xy_lost = set()                       # Auto Zero needed before moving
        self._xy_zeroing = set()
        self._xy_restored = set()                   # first read since the start done
        self.api_state = {}
        self.mqtt = None

        # ---- Window ----
        self.title(self.cfg["title"])
        self.geometry("1360x780")
        self.minsize(1180, 680)
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")
        if self.cfg["icon"] and os.path.exists(self.cfg["icon"]):
            try:
                self.iconbitmap(self.cfg["icon"])
            except Exception:
                pass
        self.small_font = ctk.CTkFont(size=18)
        self.jog_font = ctk.CTkFont(size=26, weight="bold")

        # ---- State ----
        self.pos_var = {ax: ctk.StringVar(value="N/A") for ax in ("X", "Y", "Z", "R")}
        self.jog_enabled = ctk.BooleanVar(value=True)
        self.locked = ctk.BooleanVar(value=False)
        self.kb_enabled = ctk.BooleanVar(value=self.cfg["keyboard"] and keyboard is not None)
        self.step_var = ctk.StringVar(value="100" if self.unit.get() == "\u00b5m" else "0.10")
        # The switches; code reads cfg["mirror"], which other threads may use too.
        self.mirror_var = {ax: ctk.BooleanVar(value=on) for ax, on in self.cfg["mirror"].items()}
        self._goto_thread = None
        self._goto_stop = threading.Event()
        self._lock_controls = []
        self.status_var = ctk.StringVar(value="")

        # ---- Stage API: one bridge process owns every controller ----
        self.api = self._open_api()
        if self.levels and self.api:
            self._init_speed_range()
        for ax in ("X", "Y"):
            if self.conn[ax]:
                self._apply_speed(ax)
        for ax in ZR_AXES:
            if self.conn[ax]:
                self._read_motion(ax)
        if getattr(self, "_cal_problem", None):
            self._set_status(self._cal_problem)

        self._closing = threading.Event()
        self._poller = threading.Thread(target=self._poll_positions, daemon=True)
        self._poller.start()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        self._build_layout()
        self._apply_lock_state()
        self._start_extras()
        self.after(100, self.update_positions)

    # ------------------------------------------------------------------
    # API
    # ------------------------------------------------------------------
    def _open_api(self):
        """Start the API bridge and open every enabled axis. Never raises."""
        try:
            node = find_node(self.cfg["node"])
            bridge = os.path.join(self.cfg["api_dir"], "bin", "stage-bridge.js")
            api = StageApi(node, bridge, on_event=self._on_api_event)
            spec = {}
            for ax in ("X", "Y"):
                if not self.active[ax]:
                    continue
                k = ax.lower()
                spec[k] = {"pulsesPerMm": 1.0 / self.pulse_mm[ax], "limits": self.cfg[f"limits_{k}"]}
                if self.levels and k in self.levels:
                    spec[k]["levels"] = {str(l): e for l, e in self.levels[k].items()}
                port = self.cfg[f"port_{k}"]
                saved = self._xy_saved.get(ax)
                spec[k]["resume"] = ({f: saved.get(f) for f in ("raw", "pos", "level")}
                                     if saved and saved.get("port") == port else None)
                spec[k]["resumeTolerance"] = XY_RESUME_TOLERANCE
                if port.upper() == "SIM":
                    spec[k]["simulate"] = {"busyPolls": 3}
                else:
                    spec[k]["port"] = port
            mcc4 = None
            if self.cfg["zr_enabled"]:
                axes = {}
                for ax in ZR_AXES:
                    z = self.cfg["zr"][ax]
                    axes[ax.lower()] = {"index": z["index"], "pulsesPerUnit": ZR_PULSES_PER_UNIT,
                                        "limits": [round(v * ZR_PULSES_PER_UNIT) for v in z["limits"]]}
                mcc4 = {"axes": axes}
                if self.cfg["zr_port"].upper() == "SIM":
                    mcc4["simulate"] = {"axes": {str(self.cfg["zr"][ax]["index"]): {"speed": self.cfg["zr"][ax]["speed"]}
                                                 for ax in ZR_AXES}}
                else:
                    mcc4.update(port=self.cfg["zr_port"], dll=self.cfg["zr_dll"],
                                python=self.cfg["zr_python"], pythonArgs=self.cfg["zr_python_args"])
            opened = api.open(spec, max_level=48 if self.levels else MOVE_SPEED, mcc4=mcc4)
        except Exception as e:
            self._set_status(f"Stage API not available: {e}")
            return None
        problems = []
        for ax in ("X", "Y", "Z", "R"):
            info = opened.get(ax.lower())
            if info:
                self.conn[ax] = bool(info.get("ok"))
                if not info.get("ok"):
                    problems.append(f"{'Z/R' if ax in ZR_AXES else ax}: {info.get('error')}")
        for ax in ("X", "Y"):
            # An API without `resume` would take the raw counter as the position.
            if self.conn[ax] and "positionKnown" not in opened[ax.lower()]:
                try:
                    api.configure(ax.lower(), None)
                except StageError as e:
                    self.conn[ax] = False
                    problems.append(f"{ax}: {e}")
                self._xy_position_lost(ax)
        missing = [ax for ax in ("X", "Y") if self.conn[ax] and not self.cfg[f"limits_{ax.lower()}"]]
        if opened.get("warning"):
            self._set_status(opened["warning"])
        elif problems:
            self._set_status("Could not open " + "; ".join(dict.fromkeys(problems)))
        elif missing and not self._xy_lost:
            self._set_status(f"No travel limits for {', '.join(missing)} yet: run Auto Zero before moving.")
        self.log("Opened: " + ", ".join(f"{ax} {'ok' if self.conn[ax] else 'off'}" for ax in ("X", "Y", "Z", "R")
                                        if self.active[ax]))
        return api

    def _on_api_event(self, msg):
        ev, axis = msg.get("event"), str(msg.get("axis", "")).upper()
        if ev == "status" and "position" in msg:
            self._pos_pulse[axis] = msg["position"]
        elif ev == "fault":
            self._set_status(f"{axis}: lost contact ({msg.get('reason')}). Reconnecting...")
        elif ev == "reconnected":
            if axis in ("X", "Y"):
                self._resend_speed.add(axis)
            self._set_status(f"{axis}: reconnected. Check the position before moving.")
        elif ev == "positionLost" and axis in ("X", "Y"):
            self._xy_position_lost(axis)
        elif ev == "step":
            steps = {"speed": "setting speed", "origin": "returning to origin",
                     "minus end": "measuring the - end (first run only)", "plus end": "moving to the + end",
                     "center": "moving to the middle", "zero": "setting 0"}
            self._set_status(f"Auto zero: {axis} {steps.get(msg['step'], msg['step'])}...")

    # ---- X/Y position across restarts ----
    def _xy_position_lost(self, ax):
        self._xy_known[ax] = False
        self._xy_lost.add(ax)
        self._forget_xy(ax)
        self._set_status(f"{', '.join(sorted(self._xy_lost))}: position not known since the last run. "
                         "Run Auto Zero before moving.")
        self.log(f"[POSITION] {ax} not known: Auto Zero needed")

    def _write_xy(self):
        """Call with _xy_lock held."""
        try:
            save_xy_position(XY_POSITION_PATH, self._xy_saved)
            self._xy_save_failed = False
            return True
        except OSError as e:
            if not self._xy_save_failed:
                self.log(f"[POSITION] could not save X/Y: {e}")
            self._xy_save_failed = True
            return False

    def _forget_xy(self, ax):
        with self._xy_lock:
            if self._xy_saved.pop(ax, None) is not None and not self._write_xy():
                # A stale entry must not be trusted later.
                try:
                    os.remove(XY_POSITION_PATH)
                except OSError:
                    pass

    def _track_xy(self, ax, st):
        """From each position read: remember the position whenever the axis is idle."""
        tracking = st.get("tracking")
        with self._xy_lock:
            self._xy_known[ax] = bool(tracking)
            if tracking:
                self._xy_lost.discard(ax)
            if not tracking or st.get("busy") or ax in self._xy_zeroing:
                return
            entry = {"port": self.cfg[f"port_{ax.lower()}"], **tracking}
            old = self._xy_saved.get(ax)
            if ax not in self._xy_restored:
                self._xy_restored.add(ax)
                if old:
                    self.log(f"[POSITION] {ax} restored: {self._sign(ax) * entry['pos'] * self.pulse_mm[ax]:+.4f} mm"
                             f" (counter shifted {entry['raw'] - old['raw']:+d} while closed)")
            if entry != old:
                self._xy_saved[ax] = entry
                if not self._write_xy():   # try again at the next read
                    self._xy_saved[ax] = old or {}

    def _save_xy_at_exit(self):
        """After the stop: wait for X/Y to come to rest, then save where they are."""
        end = time.monotonic() + 3.0
        while time.monotonic() < end:
            xy = {n.upper(): st for n, st in self.api.positions().items() if n in ("x", "y")}
            for ax, st in xy.items():
                if "position" in st:
                    self._track_xy(ax, st)
            if not any(st.get("busy") for st in xy.values()):
                return
            time.sleep(0.05)

    def _report(self, what: str, e: Exception):
        text = str(e)
        if "pulse limits" in text and "outside" not in text:
            text = "no travel limits yet - run Auto Zero first"
        elif "outside pulse limits" in text:
            text = "target is outside the travel limits"
        self._set_status(f"{what}: {text}")
        self.log(f"[ERR] {what}: {text}")

    def _on_close(self):
        self._closing.set()
        if keyboard is not None:
            try:
                keyboard.unhook_all()
            except Exception:
                pass
        if self.api:
            try:
                self.api.stop()
            except StageError:
                pass
            try:
                self._save_xy_at_exit()
            except StageError:
                pass
            self.api.close()
        if self.mqtt:
            self.mqtt.stop()
        self.destroy()
        os._exit(0)  # the status API thread does not stop on its own

    # ------------------------------------------------------------------
    # Log (log box + monthly CSV, as MotionControl.py)
    # ------------------------------------------------------------------
    def log(self, msg: str):
        stamp = time.strftime("%Y-%m-%d %H:%M:%S")
        self._log_lines.put(f"{stamp}  {msg}")
        if self.cfg["save_log"]:
            try:
                os.makedirs(self.cfg["log_root"], exist_ok=True)
                fn = os.path.join(self.cfg["log_root"], f"log_{stamp[:7]}.csv")
                new = not os.path.exists(fn)
                with open(fn, "a", newline="", encoding="utf-8-sig") as f:
                    w = csv.writer(f)
                    if new:
                        w.writerow(["Timestamp", "Message"])
                    w.writerow([stamp, msg])
            except Exception:
                pass

    # ------------------------------------------------------------------
    # Lock
    # ------------------------------------------------------------------
    def _is_locked(self) -> bool:
        return bool(self.locked.get())

    def _apply_lock_state(self):
        locked = self._is_locked()
        if locked:
            try:
                self.stop_all()
            except Exception:
                pass
        for w in self._lock_controls:
            try:
                w.configure(state="disabled" if locked else "normal")
            except Exception:
                pass

    # ------------------------------------------------------------------
    # XY mapping (as SRC_Controller.py)
    # ------------------------------------------------------------------
    def _sign(self, ax: str) -> int:
        """Shown position (readout, plot, arrows) = sign * motor position."""
        return -1 if self.cfg["mirror"][ax] else 1

    def _motor_dirs(self, dx: int, dy: int):
        """Arrow (dx right, dy down) -> [(axis, motor direction)] for the connected axes."""
        return [(ax, d * self._sign(ax)) for ax, d in (("X", dx), ("Y", -dy)) if d and self.conn[ax]]

    def _on_mirror(self, ax: str):
        self.cfg["mirror"][ax] = bool(self.mirror_var[ax].get())
        self._setup_axes()
        save_config_value(CONFIG_PATH, "Display", f"mirror_{ax.lower()}", str(self.cfg["mirror"][ax]).lower())

    def _u(self) -> float:
        return UNITS[self.unit.get()][0]

    def _plot_extent(self):
        if self.cfg["plot_range_mm"]:
            h = float(self.cfg["plot_range_mm"])
            return (-h, h, -h, h)
        h = DEFAULT_PLOT_RANGE_MM
        lx, ly = self.cfg.get("limits_x"), self.cfg.get("limits_y")
        xs = sorted(self._sign("X") * v * self.pulse_mm["X"] for v in lx) if lx else [-h, h]
        ys = sorted(self._sign("Y") * v * self.pulse_mm["Y"] for v in ly) if ly else [-h, h]
        return (xs[0], xs[1], ys[0], ys[1])

    def _clamp_plot(self, x: float, y: float):
        x0, x1, y0, y1 = self.EXTENT
        return max(x0, min(x1, x)), max(y0, min(y1, y))

    def _setup_axes(self):
        u, name = self._u(), self.unit.get()
        self.EXTENT = self._plot_extent()
        x0, x1, y0, y1 = (v * u for v in self.EXTENT)
        ax = self.ax
        ax.clear()
        ax.set_xlim(x0, x1)
        ax.set_ylim(y0, y1)
        ax.set_aspect("equal", adjustable="box")
        ax.axvline(0, linewidth=1)
        ax.axhline(0, linewidth=1)
        ax.grid(True, linewidth=0.5)
        ax.set_xlabel(f"X ({name})")
        ax.set_ylabel(f"Y ({name})")
        (self.point,) = ax.plot([0], [0], marker="o", markersize=10, linestyle="")
        self._drawn_point = None
        self.fig.tight_layout()
        self.canvas.draw_idle()

    def _on_unit_change(self, value=None):
        old = getattr(self, "_unit_shown", "mm")
        new = self.unit.get()
        if old != new:
            try:
                step = float(self.step_var.get()) / UNITS[old][0] * UNITS[new][0]
                self.step_var.set(f"{step:.4f}".rstrip("0").rstrip(".") if new == "mm" else f"{step:g}")
            except ValueError:
                pass
        self._unit_shown = new
        self.step_unit_label.configure(text=new)
        self._setup_axes()
        save_config_value(CONFIG_PATH, "Display", "units", "um" if new != "mm" else "mm")

    # ------------------------------------------------------------------
    # Layout
    # ------------------------------------------------------------------
    def _build_layout(self):
        root = ctk.CTkFrame(self)
        root.pack(fill="both", expand=True, padx=16, pady=16)
        LEFT_W, MID_W, RIGHT_W = 520, 220, 330
        root.grid_columnconfigure(0, weight=1, minsize=LEFT_W)
        root.grid_columnconfigure(1, weight=0, minsize=MID_W)
        root.grid_columnconfigure(2, weight=0, minsize=RIGHT_W)
        root.grid_rowconfigure(0, weight=1)

        left = ctk.CTkFrame(root)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        left.grid_rowconfigure(1, weight=1)
        left.grid_columnconfigure(0, weight=1)
        mid = ctk.CTkFrame(root, width=MID_W)
        mid.grid(row=0, column=1, sticky="nsew", padx=(0, 14))
        mid.grid_columnconfigure(0, weight=1)
        mid.grid_propagate(False)
        right = ctk.CTkFrame(root, width=RIGHT_W)
        right.grid(row=0, column=2, sticky="nsew")
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(3, weight=1)
        right.grid_propagate(False)

        # ---- readout
        top = ctk.CTkFrame(left, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 6))
        for i, ax in enumerate(("X", "Y")):
            ctk.CTkLabel(top, text=f"{ax}:", font=self.small_font).grid(row=0, column=3 * i, sticky="w")
            ctk.CTkLabel(top, textvariable=self.pos_var[ax], font=self.small_font).grid(
                row=0, column=3 * i + 1, sticky="w", padx=(6, 0))
            ctk.CTkLabel(top, text="", width=50).grid(row=0, column=3 * i + 2)

        plot_frame = ctk.CTkFrame(left)
        plot_frame.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 4))
        plot_frame.grid_rowconfigure(0, weight=1)
        plot_frame.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(left, textvariable=self.status_var, font=ctk.CTkFont(size=13),
                     wraplength=LEFT_W, justify="left", anchor="w").grid(row=2, column=0, sticky="ew", padx=12, pady=(0, 8))
        self.fig = Figure(figsize=(6, 6), dpi=100)
        self.ax = self.fig.add_subplot(111)
        self.canvas = FigureCanvasTkAgg(self.fig, master=plot_frame)
        self.canvas.get_tk_widget().grid(row=0, column=0, sticky="nsew")
        self.canvas.mpl_connect("button_press_event", self._on_plot_double_click)
        self.canvas.mpl_connect("resize_event", lambda _e: self.fig.tight_layout())
        self._setup_axes()

        # ---- middle: XY controls
        self.icon_stop = ctk.CTkImage(Image.open(os.path.join(BASE_DIR, "stop.png")), size=(64, 64))
        stop_row = ctk.CTkFrame(mid, fg_color="transparent")
        stop_row.grid(row=0, column=0, sticky="w", padx=10, pady=(14, 8))
        self.stop_btn = ctk.CTkButton(stop_row, text="", image=self.icon_stop, width=64, height=64,
                                      fg_color="transparent", hover=False, border_width=0, corner_radius=0,
                                      command=self.stop_all)
        self.stop_btn.grid(row=0, column=0, rowspan=2)
        self._lock_controls.append(self.stop_btn)
        self.autozero_btn = ctk.CTkButton(stop_row, text="Auto Zero", width=100, height=40,
                                          font=self.small_font, command=self.auto_zero)
        self.autozero_btn.grid(row=0, column=1, padx=(12, 0))
        self._lock_controls.append(self.autozero_btn)
        self.gozero_btn = ctk.CTkButton(stop_row, text="Go to 0", width=100, height=32,
                                        font=self.small_font, command=self.go_to_zero)
        self.gozero_btn.grid(row=1, column=1, padx=(12, 0), pady=(8, 0))
        self._lock_controls.append(self.gozero_btn)

        row = ctk.CTkFrame(mid, fg_color="transparent")
        row.grid(row=1, column=0, sticky="w", padx=14, pady=(6, 6))
        self.jog_cb = ctk.CTkCheckBox(row, text="Jog", variable=self.jog_enabled, font=self.small_font, width=1)
        self.jog_cb.grid(row=0, column=0, sticky="w", padx=(0, 12))
        self._lock_controls.append(self.jog_cb)
        self.lock_cb = ctk.CTkCheckBox(row, text="Lock", variable=self.locked, font=self.small_font,
                                       command=self._apply_lock_state, width=1)
        self.lock_cb.grid(row=0, column=1, sticky="w")
        for i, ax in enumerate(("X", "Y")):
            sw = ctk.CTkSwitch(row, text=f"{ax} Mirror", variable=self.mirror_var[ax], font=self.small_font,
                               command=lambda ax=ax: self._on_mirror(ax))
            sw.grid(row=1 + i, column=0, columnspan=2, sticky="w", pady=(8 if i == 0 else 4, 0))
            self._lock_controls.append(sw)
        self.unit_btn = ctk.CTkSegmentedButton(row, values=list(UNITS), variable=self.unit,
                                               command=self._on_unit_change, font=self.small_font)
        self.unit_btn.grid(row=3, column=0, columnspan=2, sticky="w", pady=(10, 0))

        step_row = ctk.CTkFrame(mid, fg_color="transparent")
        step_row.grid(row=2, column=0, sticky="ew", padx=10, pady=(10, 6))
        ctk.CTkLabel(step_row, text="Step", font=self.small_font).grid(row=0, column=0, sticky="w")
        self.step_entry = ctk.CTkEntry(step_row, textvariable=self.step_var, width=100, height=34,
                                       justify="right", font=self.small_font)
        self.step_entry.grid(row=0, column=1, sticky="w", padx=(8, 0))
        self._lock_controls.append(self.step_entry)
        self.step_unit_label = ctk.CTkLabel(step_row, text=self.unit.get(), font=self.small_font)
        self.step_unit_label.grid(row=0, column=2, sticky="w", padx=(6, 0))
        self._unit_shown = self.unit.get()

        speed_row = ctk.CTkFrame(mid, fg_color="transparent")
        speed_row.grid(row=3, column=0, sticky="ew", padx=10, pady=(0, 10))
        speed_row.grid_columnconfigure(1, weight=1)
        self.speed_label = ctk.CTkLabel(speed_row, text="", font=ctk.CTkFont(size=13), anchor="w")
        self.speed_label.grid(row=1, column=0, columnspan=2, sticky="w")
        self.speed_slider = None
        self._speed_after_id = None
        if self.speed_range:
            lo, hi = self.speed_range
            ctk.CTkLabel(speed_row, text="Speed", font=self.small_font).grid(row=0, column=0, sticky="w")
            self.speed_slider = ctk.CTkSlider(speed_row, from_=lo, to=hi, number_of_steps=500,
                                              command=self._on_speed_slide)
            self.speed_slider.set(min(hi, max(lo, self.speed_mm)))
            self.speed_slider.grid(row=0, column=1, sticky="ew", padx=(8, 0))
            self._lock_controls.append(self.speed_slider)
            ctk.CTkLabel(speed_row, text=f"Range {lo:.3f} - {hi:.3f} mm/s", font=ctk.CTkFont(size=12),
                         text_color="gray45", anchor="w").grid(row=2, column=0, columnspan=2, sticky="w")
        self._show_speed()

        pad = ctk.CTkFrame(mid)
        pad.grid(row=4, column=0, sticky="n", padx=10, pady=(0, 10))
        arrows = {"\u2196": (-1, -1), "\u2191": (0, -1), "\u2197": (1, -1), "\u2190": (-1, 0),
                  "\u2192": (1, 0), "\u2199": (-1, 1), "\u2193": (0, 1), "\u2198": (1, 1)}
        layout = [["\u2196", "\u2191", "\u2197"], ["\u2190", None, "\u2192"], ["\u2199", "\u2193", "\u2198"]]
        for r in range(3):
            for c in range(3):
                sym = layout[r][c]
                if sym is None:
                    ctk.CTkLabel(pad, text="", width=48, height=48).grid(row=r, column=c, padx=3, pady=3)
                    continue
                dx, dy = arrows[sym]
                b = ctk.CTkButton(pad, text=sym, width=48, height=48, font=self.jog_font)
                b.grid(row=r, column=c, padx=3, pady=3)
                if (dx and not self.active["X"]) or (dy and not self.active["Y"]):
                    b.configure(state="disabled")
                    continue
                self._tap_hold(b, lambda dx=dx, dy=dy: self._step_move(dx, dy),
                               lambda dx=dx, dy=dy: self._start_hold_xy(dx, dy), self._stop_xy)
                self._lock_controls.append(b)

        # ---- right: Z (stamp) and R
        self.zr_entries = {}
        for i, ax in enumerate(ZR_AXES):
            self._zr_frame(right, ax).grid(row=i, column=0, sticky="ew", padx=10, pady=(10 if i == 0 else 6, 0))

        kb_row = ctk.CTkFrame(right, fg_color="transparent")
        kb_row.grid(row=2, column=0, sticky="ew", padx=12, pady=(8, 4))
        self.kb_cb = ctk.CTkCheckBox(kb_row, text="Keyboard Z (global)", variable=self.kb_enabled,
                                     font=ctk.CTkFont(size=14), width=1)
        self.kb_cb.grid(row=0, column=0, sticky="w")
        if keyboard is None:
            self.kb_cb.configure(state="disabled", text="Keyboard Z (install 'keyboard')")
        ctk.CTkButton(kb_row, text="?", width=28, height=24, command=self._show_keys).grid(row=0, column=1, padx=(8, 0))
        self._lock_controls.append(self.kb_cb)

        self.log_box = ctk.CTkTextbox(right, font=ctk.CTkFont(family="Consolas", size=11), wrap="none")
        self.log_box.grid(row=3, column=0, sticky="nsew", padx=10, pady=(4, 10))
        self.log_box.configure(state="disabled")

    def _zr_frame(self, parent, ax):
        unit = ZR_UNIT[ax]
        f = ctk.CTkFrame(parent)
        for col, width in ((0, 58), (1, 80), (2, 58), (3, 58)):  # same columns in Z and R
            f.grid_columnconfigure(col, minsize=width)
        name = "Z (stamp height)" if ax == "Z" else "R (rotation)"
        ctk.CTkLabel(f, text=name, font=ctk.CTkFont(size=16, weight="bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", padx=8, pady=(6, 0))
        ctk.CTkLabel(f, textvariable=self.pos_var[ax], font=self.small_font).grid(
            row=0, column=2, columnspan=2, sticky="e", padx=8, pady=(6, 0))
        lo, hi = self.cfg["zr"][ax]["limits"]
        ctk.CTkLabel(f, text=f"limits {lo:g} to {hi:g} {unit}", font=ctk.CTkFont(size=11),
                     text_color="gray45").grid(row=1, column=0, columnspan=5, sticky="w", padx=8)

        def entry(row, col, label, value, width=70):
            ctk.CTkLabel(f, text=label, font=ctk.CTkFont(size=14)).grid(row=row, column=col, sticky="e", padx=(8, 4), pady=3)
            e = ctk.CTkEntry(f, width=width, justify="right")
            e.insert(0, value)
            e.grid(row=row, column=col + 1, sticky="w", pady=3)
            self._lock_controls.append(e)
            return e

        abs_e = entry(2, 0, "Abs", "0")
        b = ctk.CTkButton(f, text="Go", width=44, command=lambda: self._zr_abs(ax))
        b.grid(row=2, column=2, padx=4)
        self._lock_controls.append(b)
        rel_e = entry(3, 0, "Rel", "0.010" if ax == "Z" else "1")
        for col, sgn, sym in ((2, +1, "+"), (3, -1, "\u2212")):
            b = ctk.CTkButton(f, text=sym, width=44, font=ctk.CTkFont(size=18, weight="bold"))
            b.grid(row=3, column=col, padx=(4, 0) if col == 2 else (2, 4))
            self._tap_hold(b, lambda s=sgn: self._zr_rel(ax, s), lambda s=sgn: self._zr_hold(ax, s),
                           lambda: self._zr_stop(ax))
            self._lock_controls.append(b)
        v_e = entry(4, 0, f"Speed", "")
        a_e = entry(5, 0, f"Accel", "")
        ctk.CTkLabel(f, text=f"{unit}/s", font=ctk.CTkFont(size=12)).grid(row=4, column=2, sticky="w")
        ctk.CTkLabel(f, text=f"{unit}/s\u00b2", font=ctk.CTkFont(size=12)).grid(row=5, column=2, sticky="w")
        v_e.bind("<Return>", lambda _e: self._zr_set_motion(ax))
        a_e.bind("<Return>", lambda _e: self._zr_set_motion(ax))
        b = ctk.CTkButton(f, text="Set", width=44, command=lambda: self._zr_set_motion(ax))
        b.grid(row=4, column=3, rowspan=2, padx=(2, 4))
        self._lock_controls.append(b)

        btns = ctk.CTkFrame(f, fg_color="transparent")
        btns.grid(row=6, column=0, columnspan=5, sticky="ew", padx=6, pady=(4, 8))
        for i, (txt, cmd) in enumerate(((f"Home {ax} (go to 0)", lambda: self._zr_home(ax)),
                                        (f"Stop {ax}", lambda: self._zr_stop(ax)),
                                        ("Defaults", lambda: self._zr_defaults(ax)))):
            b = ctk.CTkButton(btns, text=txt, width=(116, 74, 78)[i], height=28, command=cmd,
                              fg_color="#B71C1C" if txt.startswith("Stop") else None)
            b.grid(row=0, column=i, padx=2)
            if not txt.startswith("Stop"):
                self._lock_controls.append(b)
        self.zr_entries[ax] = {"abs": abs_e, "rel": rel_e, "speed": v_e, "accel": a_e}
        if not self.active[ax]:
            for w in f.winfo_children():
                try:
                    w.configure(state="disabled")
                except Exception:
                    pass
        return f

    def _tap_hold(self, btn, on_tap, on_hold, on_release_hold):
        """Short press = on_tap; press longer than TAP_MS = on_hold until release.
        Hold is skipped (press acts as a tap) when the Jog box is off."""
        st = {"job": None, "held": False, "down": False}

        def press(_e):
            if self._is_locked() or str(btn.cget("state")) == "disabled":
                return
            st.update(down=True, held=False)
            if self.jog_enabled.get():
                st["job"] = self.after(TAP_MS, start)

        def start():
            st["job"] = None
            if st["down"]:
                st["held"] = True
                on_hold()

        def release(_e, tap=True):
            if not st["down"]:
                return
            st["down"] = False
            if st["job"] is not None:
                self.after_cancel(st["job"])
                st["job"] = None
            if st["held"]:
                st["held"] = False
                on_release_hold()
            elif tap and not self._is_locked():
                on_tap()

        btn.bind("<ButtonPress-1>", press)
        btn.bind("<ButtonRelease-1>", release)
        btn.bind("<Leave>", lambda e: release(e, tap=False))

    def _show_keys(self):
        messagebox.showinfo("Keyboard Z (works in any window)", (
            "Ctrl + Up / Down: move Z up / down at the slow jog speed while held\n"
            "Ctrl + .  /  Ctrl + ,  : tap = Z +/- 0.025 mm; hold = move at 0.025 mm/s\n"
            "Alt + NumLock: Z + 0.010 mm\n"
            "Shift + Alt + NumLock: Z - 0.010 mm\n"
            "Ctrl + Alt + NumLock: Z + 0.001 mm\n"
            "Shift + Ctrl + Alt + NumLock: Z - 0.001 mm\n\n"
            "Same keys as the old MotionControl program. Z stays inside its limits."))

    # ------------------------------------------------------------------
    # XY motion
    # ------------------------------------------------------------------
    def _on_plot_double_click(self, event):
        if self._is_locked() or event.inaxes != self.ax or not getattr(event, "dblclick", False):
            return
        if event.button != 1 or event.xdata is None or event.ydata is None:
            return
        u = self._u()
        x_plot, y_plot = self._clamp_plot(float(event.xdata) / u, float(event.ydata) / u)
        self.goto_xy_mm(self._sign("X") * x_plot, self._sign("Y") * y_plot)

    def go_to_zero(self):
        self.goto_xy_mm(0.0, 0.0)

    def goto_xy_mm(self, x_mm: float, y_mm: float):
        if self._is_locked():
            return
        self._goto_stop.set()
        if self._goto_thread and self._goto_thread.is_alive():
            self._stop_xy()
        self._goto_stop = threading.Event()
        self._goto_thread = threading.Thread(target=self._goto_worker, args=(x_mm, y_mm, self._goto_stop), daemon=True)
        self._goto_thread.start()

    def _goto_worker(self, x_mm, y_mm, stop_event):
        for ax, mm in (("X", x_mm), ("Y", y_mm)):
            if stop_event.is_set():
                return
            if self.conn[ax]:
                try:
                    self.api.move_to(ax.lower(), round(mm / self.pulse_mm[ax]) * self.pulse_mm[ax])
                except StageError as e:
                    self._report(f"Go to {ax}", e)

    def _get_step_mm(self) -> float:
        try:
            v = float(self.step_var.get()) / self._u()
            return v if (math.isfinite(v) and v > 0) else 0.0
        except Exception:
            return 0.0

    def _step_move(self, dx: int, dy: int):
        step_mm = self._get_step_mm()
        if self._is_locked() or step_mm <= 0:
            return
        for ax, direction in self._motor_dirs(dx, dy):
            pulses = round(step_mm / self.pulse_mm[ax])
            if not pulses:
                continue
            try:
                self.api.move_by(ax.lower(), direction * pulses * self.pulse_mm[ax])
            except StageError as e:
                self._report(f"Step {ax}", e)

    def _start_hold_xy(self, dx: int, dy: int):
        for ax, direction in self._motor_dirs(dx, dy):
            try:
                self.api.hold(ax.lower(), direction, HOLD_PULSES)
            except StageError as e:
                self._report(f"Move {ax}", e)

    def _stop_xy(self):
        self._goto_stop.set()
        for ax in ("X", "Y"):
            if self.conn[ax]:
                try:
                    self.api.stop(ax.lower())
                except StageError as e:
                    self._report(f"Stop {ax}", e)

    # ---- XY speed (calibrated SRC-101A levels) ----
    def _init_speed_range(self):
        lo, hi = 0.0, float("inf")
        for ax in ("X", "Y"):
            if self.conn[ax]:
                try:
                    r = self.api.speed_range(ax.lower())
                except StageError as e:
                    self._report(f"Speed range {ax}", e)
                    return
                lo, hi = max(lo, r["min"]), min(hi, r["max"])
        if lo < hi:
            self.speed_range = (lo, hi)
            if self.speed_mm is None or not (lo <= self.speed_mm <= hi):
                table = self.levels.get("x") or next(iter(self.levels.values()))
                self.speed_mm = min(hi, max(lo, table[MOVE_SPEED]["speed"] * self.pulse_mm["X"]))

    def _apply_speed(self, ax: str):
        try:
            if self.speed_range:
                self._applied[ax] = self.api.speed_mm(ax.lower(), self.speed_mm)
            else:
                self._applied[ax] = self.api.speed(ax.lower(), MOVE_SPEED)
        except StageError as e:
            self._report(f"Speed {ax}", e)

    def _show_speed(self):
        got = {ax: a for ax, a in self._applied.items() if a and a.get("mmPerSec")}
        if not self.speed_range:
            self.speed_label.configure(text=f"Speed level {MOVE_SPEED} (no speed calibration)")
        elif got:
            parts = "\n".join(f"{ax}: {a['mmPerSec']:.3f} mm/s (level {a['level']})" for ax, a in sorted(got.items()))
            self.speed_label.configure(text=f"Actual\n{parts}", justify="left")
        else:
            self.speed_label.configure(text=f"Requested {self.speed_mm:.3f} mm/s")

    def _on_speed_slide(self, value):
        self.speed_mm = float(value)
        self.speed_label.configure(text=f"Requested {self.speed_mm:.3f} mm/s ...")
        if self._speed_after_id is not None:
            self.after_cancel(self._speed_after_id)
        self._speed_after_id = self.after(300, self._commit_speed)

    def _commit_speed(self):
        self._speed_after_id = None
        if self._is_locked():
            return
        for ax in ("X", "Y"):
            if self.conn[ax]:
                self._apply_speed(ax)
        self._show_speed()
        save_config_value(CONFIG_PATH, "Motion", "speed_mm_s", f"{self.speed_mm:.4f}")

    # ---- Auto Zero (XY only) ----
    def _set_status(self, text: str):
        self._status_msg = text

    def auto_zero(self):
        """Origin return, then the + stroke end, then 0 at the middle; limits = ends - margin."""
        if self._is_locked():
            return
        if self._goto_thread and self._goto_thread.is_alive():
            messagebox.showwarning("Auto Zero", "The stage is still moving. Wait or press Stop first.")
            return
        axes = [ax for ax in ("X", "Y") if self.conn[ax]]
        if not axes:
            return
        if not messagebox.askyesno("Auto Zero (X/Y)",
                                   "Each XY axis will drive to its origin end, then to its + stroke end, then back "
                                   "to the middle, and set 0 there. About 2 minutes per axis. Z and R do not move.\n\n"
                                   "Make sure nothing on the XY stage can collide. Press Stop at any time to abort. "
                                   "Continue?"):
            return
        self.log("[AUTO ZERO] start " + "/".join(axes))
        self._goto_stop.set()
        self._goto_stop = threading.Event()
        self._goto_thread = threading.Thread(target=self._auto_zero_worker, args=(axes, self._goto_stop), daemon=True)
        self._goto_thread.start()

    def _auto_zero_axis(self, ax: str) -> str:
        key = f"minus_end_pulses_{ax.lower()}"
        # The counter restarts on the way: a position saved before must not be
        # found again if the program dies meanwhile.
        with self._xy_lock:
            self._xy_zeroing.add(ax)
        self._forget_xy(ax)
        try:
            result = self.api.auto_zero(ax.lower(), minus_end_pulses=self.cfg.get(key),
                                        margin=round(self.cfg["limit_margin_mm"] / self.pulse_mm[ax]),
                                        level=AUTO_ZERO_SPEED)
        finally:
            with self._xy_lock:
                self._xy_zeroing.discard(ax)
        if self.cfg.get(key) is None:
            self.cfg[key] = result["minus"]
            save_config_value(CONFIG_PATH, "Motion", key, str(result["minus"]))
        lo, hi = result["limits"]
        self.cfg[f"limits_{ax.lower()}"] = [lo, hi]
        self._range_dirty = True
        save_config_value(CONFIG_PATH, "Motion", f"limits_{ax.lower()}", f"{lo},{hi}")
        return f"{ax} span {result['span']:,d}"

    def _auto_zero_worker(self, axes, stop_event):
        done = []
        try:
            for ax in axes:
                if stop_event.is_set():
                    raise StageError("stopped")
                done.append(self._auto_zero_axis(ax))
            self._set_status(f"Auto zero done: 0 is the middle ({'; '.join(done)} pulses).")
            self.log(f"[AUTO ZERO] done ({'; '.join(done)})")
        except StageError as e:
            if len(done) < len(axes):
                ax = axes[len(done)]
                self.cfg[f"limits_{ax.lower()}"] = None
                self._range_dirty = True
                save_config_value(CONFIG_PATH, "Motion", f"limits_{ax.lower()}", "")
            ok = f" ({', '.join(d.split()[0] for d in done)} already zeroed)" if done else ""
            self._set_status(f"Auto zero stopped: {e}. Position not zeroed{ok}; run Auto Zero again before moving.")
            self.log(f"[AUTO ZERO] stopped: {e}")
        finally:
            for ax in axes:
                self._apply_speed(ax)

    def stop_all(self):
        """Big Stop: every axis, X Y Z R; also aborts Auto Zero."""
        try:
            self._goto_stop.set()
        except Exception:
            pass
        if self.api and any(self.conn.values()):
            try:
                self.api.stop()
            except StageError as e:
                self._report("Stop", e)
        self.log("[STOP] all axes")

    # ------------------------------------------------------------------
    # Z / R motion (MCC-4)
    # ------------------------------------------------------------------
    def _zr_pos(self, ax) -> float:
        return self._pos_pulse[ax] / ZR_PULSES_PER_UNIT

    def _zr_clamp(self, ax, value: float):
        lo, hi = self.cfg["zr"][ax]["limits"]
        return max(lo, min(hi, value))

    def _zr_ok(self, ax) -> bool:
        return self.conn[ax] and not self._is_locked()

    def _zr_move_to(self, ax, target: float, tag: str):
        clamped = self._zr_clamp(ax, target)
        if abs(clamped - target) > 1e-9:
            lo, hi = self.cfg["zr"][ax]["limits"]
            self.log(f"[{tag}] {ax} target capped to {lo:g} to {hi:g} {ZR_UNIT[ax]}")
        try:
            self.api.move_to(ax.lower(), round(clamped * ZR_PULSES_PER_UNIT) / ZR_PULSES_PER_UNIT)
            self._zr_gui_move[ax] = True
            self.log(f"[{tag}] {ax} -> {clamped:.4f} {ZR_UNIT[ax]}")
        except StageError as e:
            self._report(f"{tag} {ax}", e)

    def _zr_abs(self, ax):
        if not self._zr_ok(ax):
            return
        try:
            target = float(self.zr_entries[ax]["abs"].get().strip() or "0")
        except ValueError:
            return self.log(f"[ABS] bad input for {ax}")
        self._zr_move_to(ax, target, "ABS")

    def _zr_rel(self, ax, sgn: int):
        if not self._zr_ok(ax):
            return
        try:
            step = float(self.zr_entries[ax]["rel"].get().strip() or "0") * sgn
        except ValueError:
            return self.log(f"[REL] bad input for {ax}")
        if step:
            self._zr_move_to(ax, self._zr_pos(ax) + step, "REL")

    def _zr_home(self, ax):
        if self._zr_ok(ax):
            self._zr_move_to(ax, 0.0, "HOME")

    def _zr_hold(self, ax, direction: int):
        """Move toward the limit at the axis' speed until the button is released."""
        if not self._zr_ok(ax):
            return
        try:
            self.api.hold(ax.lower(), direction, HOLD_PULSES)
            self.log(f"[JOG] {ax} {'+' if direction > 0 else '-'}")
        except StageError as e:
            self._report(f"Jog {ax}", e)

    def _zr_stop(self, ax):
        if not self.conn[ax]:
            return
        try:
            self.api.stop(ax.lower())
            self.log(f"[STOP] {ax}")
        except StageError as e:
            self._report(f"Stop {ax}", e)

    def _read_motion(self, ax):
        try:
            self._motion[ax] = self.api.motion(ax.lower())
        except StageError as e:
            self._report(f"Read {ax} speed", e)

    def _zr_set_motion(self, ax, speed=None, accel=None, confirm=True):
        if not self._zr_ok(ax):
            return
        e = self.zr_entries[ax]
        try:
            speed = float(e["speed"].get()) if speed is None else speed
            accel = float(e["accel"].get()) if accel is None else accel
        except ValueError:
            return self.log(f"[PARAM] bad speed/accel for {ax}")
        if not (speed > 0 and accel > 0):
            return self.log(f"[PARAM] speed and accel must be > 0")
        old = self._motion.get(ax) or {}
        if abs(speed - old.get("speed", -1)) < 1e-6 and abs(accel - old.get("accel", -1)) < 1e-6:
            return
        u = ZR_UNIT[ax]
        if confirm and not messagebox.askyesno(
                "Confirm", f"Axis {ax}\n\nSpeed {old.get('speed', float('nan')):.3f} \u2192 {speed:.3f} {u}/s\n"
                           f"Accel {old.get('accel', float('nan')):.3f} \u2192 {accel:.3f} {u}/s\u00b2"):
            self._fill_motion(ax, force=True)
            return
        try:
            self._motion[ax] = self.api.set_motion(ax.lower(), speed, accel)
            self.log(f"[PARAM] {ax} speed {speed:.3f} {u}/s, accel {accel:.3f} {u}/s\u00b2")
        except StageError as err:
            self._report(f"Set {ax} speed", err)
        self._fill_motion(ax, force=True)

    def _zr_defaults(self, ax):
        z = self.cfg["zr"][ax]
        self._zr_set_motion(ax, z["speed"], z["accel"])

    def _fill_motion(self, ax, force=False):
        m = self._motion.get(ax) or {}
        for key in ("speed", "accel"):
            e = self.zr_entries[ax][key]
            if key in m and (force or (self.focus_get() is not getattr(e, "_entry", e))):
                text = f"{m[key]:.3f}"
                if e.get() != text:
                    e.delete(0, "end")
                    e.insert(0, text)

    # ---- keyboard (global, as MotionControl.py) ----
    def _start_extras(self):
        if keyboard is not None and self.cfg["keyboard"]:
            self._keys = queue.Queue()
            self._held = {}
            self._key_jog = False
            try:
                keyboard.hook(lambda ev: self._keys.put((ev.event_type, ev.name, keyboard.is_pressed("shift"),
                                                         keyboard.is_pressed("ctrl"), keyboard.is_pressed("alt"))))
                self.after(20, self._drain_keys)
            except Exception as e:
                self.log(f"[KEYS] keyboard hook failed: {e}")
        if self.cfg["api_enabled"] and Flask is not None:
            threading.Thread(target=self._run_status_api, daemon=True).start()
        settings = load_mqtt_settings(CONFIG_PATH, self.cfg["mqtt_config"])
        if settings and mqtt is not None and settings["host"]:
            try:
                self.mqtt = MqttPublisher(settings, self.log)
            except Exception as e:
                self.log(f"[MQTT] {e}")

    def _run_status_api(self):
        app = Flask("pearl_stage")

        @app.route("/api/status")
        def status():
            return jsonify(self.api_state)

        try:
            import logging
            logging.getLogger("werkzeug").setLevel(logging.ERROR)
            app.run("0.0.0.0", self.cfg["api_port"], debug=False, use_reloader=False)
        except Exception as e:
            self.log(f"[API] status API not started: {e}")

    def _drain_keys(self):
        try:
            while True:
                self._on_key(*self._keys.get_nowait())
        except queue.Empty:
            pass
        if not self._closing.is_set():
            self.after(20, self._drain_keys)

    def _on_key(self, kind, name, shift, ctrl, alt):
        if not (self.kb_enabled.get() and self.conn["Z"]) or self._is_locked() or not name:
            return
        key = {"num lock": "numlock", ".": "period", "decimal": "period", "dot": "period",
               ",": "comma"}.get(name.lower(), name.lower())
        if kind == "down":
            if key in self._held:
                return  # auto-repeat
            if self._zr_gui_move["Z"] and self._busy["Z"]:
                return  # Abs / Home move running (as MotionControl.py)
            if key == "numlock" and alt:
                step = (-0.001 if shift and ctrl else -0.010 if shift else +0.001 if ctrl else +0.010)
                self._held[key] = {"hold": False}
                self._key_step(step)
            elif key in ("period", "comma") and ctrl:
                step = 0.025 if key == "period" else -0.025
                info = {"hold": False, "step": step}
                info["job"] = self.after(500, lambda: self._key_hold(key))
                self._held[key] = info
            elif key in ("up", "down") and ctrl:
                self._held[key] = {"hold": True}
                jog = self.cfg["zr"]["Z"]["jog_slow"]
                self._key_jog_start(+1 if key == "up" else -1, jog, self.cfg["zr"]["Z"]["accel"])
        elif kind == "up":
            info = self._held.pop(key, None)
            if not info:
                return
            if info.get("job") is not None and not info["hold"]:
                self.after_cancel(info["job"])
                self._key_step(info["step"])
            elif info["hold"]:
                self._key_jog_stop()

    def _key_hold(self, key):
        info = self._held.get(key)
        if info and not info["hold"]:
            info["hold"] = True
            self._key_jog_start(1 if info["step"] > 0 else -1, abs(info["step"]), 0.5)

    def _key_step(self, step):
        target = self._zr_clamp("Z", self._zr_pos("Z") + step)
        if abs(target - self._zr_pos("Z")) < 1e-7:
            return
        try:
            self.api.move_to("z", round(target * ZR_PULSES_PER_UNIT) / ZR_PULSES_PER_UNIT)
            self.log(f"[STEP] Z {'UP' if step > 0 else 'DOWN'} {abs(step):.3f} mm")
        except StageError as e:
            self._report("Step Z", e)

    def _key_jog_start(self, direction, speed, accel):
        """Hold-to-move at a jog speed; the axis' own speed is restored on release."""
        try:
            self._jog_restore = dict(self._motion.get("Z") or {})
            self.api.set_motion("z", speed, accel)
            self.api.hold("z", direction, HOLD_PULSES)
            self._key_jog = True
            self.log(f"[VEL] Jog Z {'+' if direction > 0 else '-'} at {speed} mm/s")
        except StageError as e:
            self._report("Jog Z", e)

    def _key_jog_stop(self):
        if not self._key_jog:
            return
        self._key_jog = False
        self._zr_stop("Z")
        r = getattr(self, "_jog_restore", {})
        if r.get("speed") and r.get("accel"):
            try:
                self.api.set_motion("z", r["speed"], r["accel"])
            except StageError as e:
                self._report("Restore Z speed", e)

    # ------------------------------------------------------------------
    # Polling and display
    # ------------------------------------------------------------------
    def _poll_positions(self):
        failures = 0
        while not self._closing.is_set():
            while self._resend_speed:
                self._apply_speed(self._resend_speed.pop())
            if self.api and any(self.conn.values()):
                try:
                    for name, st in self.api.positions().items():
                        ax = name.upper()
                        if "position" in st:
                            self._pos_pulse[ax] = st["position"]
                            self._busy[ax] = bool(st.get("busy"))
                            if ax in ("X", "Y"):
                                self._track_xy(ax, st)
                            if ax in ZR_AXES and not st.get("busy"):
                                self._zr_gui_move[ax] = False
                    failures = 0
                except StageError:
                    failures += 1
                    if failures == 20:
                        self._set_status("Lost contact with the stage API. Restart the program.")
            self._closing.wait(POLL_INTERVAL_S)

    def _publish_state(self, x_mm, y_mm):
        state = {"x_position": round(x_mm, 4), "y_position": round(y_mm, 4)}
        for ax in ZR_AXES:
            k = ax.lower()
            state[f"{k}_position"] = round(self._zr_pos(ax), 4)
            m = self._motion.get(ax) or {}
            state[f"{k}_velocity"] = round(m.get("speed", 0.0), 4)
            state[f"{k}_acceleration"] = round(m.get("accel", 0.0), 4)
        changed = state != self.api_state
        self.api_state = state
        now = time.monotonic()
        if self.mqtt and changed and now - getattr(self, "_mqtt_t", 0) >= 0.2:
            self._mqtt_t = now
            self.mqtt.publish(state)

    @staticmethod
    def _set_var(var, text):
        if var.get() != text:
            var.set(text)

    def update_positions(self):
        try:
            x_motor = self._pos_pulse["X"] * self.pulse_mm["X"] if self.conn["X"] else 0.0
            y_motor = self._pos_pulse["Y"] * self.pulse_mm["Y"] if self.conn["Y"] else 0.0
            x_plot, y_plot = self._sign("X") * x_motor, self._sign("Y") * y_motor
            if self._range_dirty:
                self._range_dirty = False
                self._setup_axes()
            u, (_, fmt) = self._u(), UNITS[self.unit.get()]
            name = self.unit.get()
            # Only touch widgets whose text changed: redrawing every 100 ms
            # while idle cost about half a CPU core.
            for ax, v in (("X", x_plot), ("Y", y_plot)):
                self._set_var(self.pos_var[ax], f"{fmt.format(v * u + 0.0)} {name}{'' if self._xy_known[ax] else ' ?'}" if self.conn[ax] else
                              ("not connected" if self.active[ax] else "N/A"))
            for ax in ZR_AXES:
                self._set_var(self.pos_var[ax], f"{self._zr_pos(ax):+.4f} {ZR_UNIT[ax]}" if self.conn[ax] else
                              ("not connected" if self.active[ax] else "off"))
                self._fill_motion(ax)
            px, py = self._clamp_plot(x_plot, y_plot)
            drawn = (px * u, py * u)
            if drawn != getattr(self, "_drawn_point", None):
                self._drawn_point = drawn
                self.point.set_data([drawn[0]], [drawn[1]])
                self.canvas.draw_idle()
            if self.status_var.get() != self._status_msg:
                self.status_var.set(self._status_msg)
            self._publish_state(x_motor, y_motor)
            lines = []
            while not self._log_lines.empty():
                lines.append(self._log_lines.get_nowait())
            if lines:
                self.log_box.configure(state="normal")
                self.log_box.insert("end", "\n".join(lines) + "\n")
                self.log_box.see("end")
                self.log_box.configure(state="disabled")
        except Exception:
            pass
        self.after(100, self.update_positions)


if __name__ == "__main__":
    PearlStageGUI().mainloop()
