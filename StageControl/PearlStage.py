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

/api/inputs (this PC only) lists what the user did in the window, for
Recorder/PearlRecorder.py.

/api/v1/command (this PC only) lets another program step the axes, in the format
of the Transfer Star API. It works only while "Remote X/Y" or "Remote Z/R" is on;
both are off at every start, and Lock and every Stop button switch them off again.
A Stop sent by a program leaves them on; it counts up "stops" in /api/v1/status.
xy/speed {"speed": mm/s} sets the speed of X and Y, as the Speed boxes do.
z/go {"position": mm, "speed": mm/s, "alive_s": 1.0} is one move of Z without a pause, xy/go {"axis", "position",
"alive_s"} one of X or Y, over the whole travel if asked. It goes on only while z/alive or xy/alive {} comes at least
every alive_s: a program that hangs must not leave the stamp coming down. z/halt, xy/halt {} end it at once; that is
no Stop. The person's Z speed is back after each one, however it ended.

The window follows the Transfer Star control panel (ui_theme.py).

See INSTALL.md in the repository root.
"""
import os, sys, math, time, json, csv, queue, tempfile, threading, configparser
from collections import deque
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qsl, urlsplit
import tkinter as tk
from tkinter import filedialog, messagebox
import ui_theme as ui
from ui_theme import T
from stage_api import StageApi, StageError, find_node

try:  # optional extras: the stage works without them
    import keyboard
except Exception:  # pragma: no cover
    keyboard = None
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
STEP_GAP_MS = 200            # Z/R steps made faster than this are sent as one move
KEY_LATE_S = 0.5             # keys pressed while the window was held up are dropped
DEFAULT_PLOT_RANGE_MM = 8.75  # before Auto Zero: half the SGDC10-13's 17.5 mm travel
# 10 nm per count at speed level 24 (SGDC10-13, 0.5 mm lead; measured on Pearl's X/Y stage).
DEFAULT_PULSE_MM = 0.00001
UNITS = {"mm": (1.0, "{:+.4f}"), "\u00b5m": (1000.0, "{:+.2f}")}
SPEED_BOXES = (0.15, 0.25, 0.50, 0.75, 1.00)   # X/Y mm/s; those the controllers can do are shown
PLOT_PX, PLOT_MARGIN = 236, 14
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
# or switched off meanwhile, the last position is shown as not confirmed (" ?").
# X/Y can still be moved then, but without travel limits: a hold runs until
# release or until the controller feels the end, and steps go 1 mm at most.
XY_POSITION_PATH = os.path.join(BASE_DIR, "xy_position.json")
# Controller counts the counter may have shifted while the program was closed
# (0.1 mm at level 24). Shifts up to 0.05 mm were seen with nothing connected.
# Such a shift is followed; a larger one needs Auto Zero.
XY_RESUME_TOLERANCE = 10_000
# After Auto Zero, moves stay this far inside the measured stroke ends. 0.3 mm
# covers the end-stop overcount Auto Zero leaves (25-170 um) and the ~1-2 %
# open-loop error of long moves. Touching an end shifts the coordinate.
DEFAULT_LIMIT_MARGIN_MM = 0.3
NO_GO = "NG to G:"            # ends the API's text when an SRC-101A does not start a move
# Auto Zero drives from end to end and back at each fast speed, on the mounted stage. The stroke is known, so the counts give the
# distance per count of each level and direction: on the bench the levels had other ratios than under the load, up to 15 %.
STROKE_MM = 17.5              # travel of the SGDC10-13 from end to end (SIGMA KOKI's manual)
XY_EDGES_PATH = os.path.join(BASE_DIR, "xy_edges.json")
EDGE_MIN_MM_S = 0.4           # Speed boxes from here on are measured; below, level 24 is used, whose scale is pulse_mm
# Distance per count against the bench table. Seen on Pearl: -2 % (level 47) to +4 % (level 43), and 2-4 % between runs.
# Something that stops an axis early gives too few counts, that is more distance per count: so this side is the narrow one.
EDGE_OFF_MIN, EDGE_OFF_MAX = -0.20, 0.10
# One step of another program, at most: mm, R in degrees. Z goes down (-) in smaller steps than up.
REMOTE_MAX_STEP = {"X": 3.0, "Y": 3.0, "Z": 0.05, "R": 2.0}
REMOTE_MAX_DOWN_MM = 0.01
# The fastest z/go. The window itself has no limit; by hand Z ran 7.7 mm up at 1.0 mm/s without trouble (recording of
# 26 Dec 2026). Down it is slower: let go at 1.0 mm/s Z came to rest 0.4 to 0.8 mm later, at 0.2 mm/s 0.04 to 0.06 mm.
Z_GO_FASTEST = {"up": 1.0, "down": 0.2}
Z_GO_SLOWEST = 0.0005
GO_ALIVE_S = (0.3, 5.0)
REMOTE_ZR_GAP_S = 0.4         # the MCC-4 stopped answering after many moves in a short time
REMOTE_READ_S = 1.0           # no news from the controllers for longer: a remote step waits for the next reading
REMOTE_WAIT_S = 3.0           # a request the window could not take by then is dropped
JUMP_READS = 3                # Z or R somewhere else all at once: only this many reads in a row make it true
MQTT_GAP_S, MQTT_REPEAT_S = 0.2, 5.0   # at most this often while something changes; again this often when nothing does
ZR_LOST_S = 2.0               # Z/R not readable for longer: its controller may have restarted
ZR_SAME_READS = 5             # back again: this many reads in a row must give the Z and R from before the loss
API_MUTE = 3                  # so often in a row no answer at all from the link program, 3 s each: it is ended and started again
API_STUCK_S = 40.0            # and if an axis cannot be read for so long. Twice as long each time, up to 16 times: the controller may be off
PORT_RETRY_S = 2.0
WINDOW_LOCK = os.path.join(tempfile.gettempdir(), "pearl_stage_window.lock")       # held by the one stage window of this PC
ZR_AWAY_MAX_S = 300           # away for longer: somebody may have worked on it, Remote Z/R goes off

# ---------------------------------------------------------------------------
# Z / R (MCC-4)
# ---------------------------------------------------------------------------
ZR_PULSES_PER_UNIT = 10000   # API pulses per mm (Z) or degree (R): 0.1 um
ZR_AXES = ("Z", "R")
ZR_UNIT = {"Z": "mm", "R": "\u00b0"}
DEFAULT_API_DIR = os.path.join(os.path.dirname(REPO_DIR), "onway-3-axis-long-range")


def only_window(path: str, wait_s: float = 25.0):
    """The lock file, to be kept open, if this is the only stage window; else why not. A window that is closing is waited for."""
    try:
        import msvcrt
    except ImportError:                        # not Windows: no check
        return open(path, "a+")
    f, end = open(path, "a+"), time.monotonic() + wait_s
    while True:
        try:
            os.lseek(f.fileno(), 10**6, os.SEEK_SET)             # far behind the text: Windows lets nobody read near a locked byte
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
            window_says(f, "open")
            return f
        except OSError:
            with open(path) as other:
                closing = other.read(7) == "closing"
        if not closing or time.monotonic() > end:
            f.close()
            return ("The last stage window is still closing. Wait until it is gone, then start again." if closing else
                    "The stage window is open already. Use that one: it may lie behind other windows, look at the task bar.")
        time.sleep(0.3)


def window_says(f, text: str) -> None:
    f.seek(0)
    f.truncate()
    f.write(text)
    f.flush()


def _parse_pair(text, cast=int):
    """'lo,hi' -> [lo, hi] (lo < hi), or None."""
    try:
        lo, hi = (cast(v) for v in str(text).split(","))
        return [lo, hi] if lo < hi else None
    except Exception:
        return None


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

    use_axes = 1 if get("Axes", "use_axes", 2, int) == 1 else 2
    single = "Y" if get("Axes", "single_axis", "X").strip().upper() == "Y" else "X"

    zr = {}
    for ax, lo_hi, speed, accel, jog in (("Z", "0,17", 0.1, 0.5, 0.1), ("R", "-360,360", 0.5, 0.5, 0.2)):
        k = ax.lower()
        zr[ax] = dict(
            index=get("ZR", f"{k}_index", 1 if ax == "Z" else 0, int),
            limits=_parse_pair(get("ZR", f"{k}_limits", lo_hi), float) or _parse_pair(lo_hi, float),
            speed=get("ZR", f"{k}_speed", speed, float),
            accel=get("ZR", f"{k}_accel", accel, float),
            jog_slow=_positive(get("ZR", f"{k}_jog_slow", None, float)) or jog,
        )
    return dict(
        use_axes=use_axes, single_axis=single,
        port_x=get("Hardware", "port_x", "COM10").strip(),
        port_y=get("Hardware", "port_y", "COM11").strip(),
        pulse_mm={ax: _positive(get("Motion", f"pulse_mm_{ax.lower()}", None, float))
                  or _positive(get("Motion", "pulse_mm", None, float)) or DEFAULT_PULSE_MM for ax in ("X", "Y")},
        speed_mm_s=get("Motion", "speed_mm_s", None, float),
        plot_range_mm=_positive(get("Motion", "plot_range_mm", None, float)),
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


def load_xy_position(path: str):
    """(saved, last), both {} if missing or unreadable. saved: {"X": {"port", "raw", "pos",
    "level"}, ...}, confirmed. last: where X/Y were, confirmed or not: {"X": {"port", "pos"}, ...}."""
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        saved = {ax: data[ax] for ax in ("X", "Y") if isinstance(data.get(ax), dict)}
        last = {ax: {"port": e["port"], "pos": float(e["pos"])} for ax, e in {**data.get("last", {}), **saved}.items()}
        return saved, {ax: e for ax, e in last.items() if math.isfinite(e["pos"])}
    except Exception:
        return {}, {}


def save_xy_position(path: str, data: dict) -> None:
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f)
    os.replace(tmp, path)


def edge_table(forth: dict, back: dict, bench: dict, pulse_mm: float) -> dict:
    """{level: counts from the - to the + end}, {level: counts the other way} -> {level: {"scale", "back", "speed"}} for the API,
    with level 24 as it is (pulse_mm per count) and the slower ones as on the bench. ValueError if the counts cannot be right."""
    # The slower ones, 0.14 mm/s and up, are for the last few um. Auto Zero cannot measure most of them (no end is felt below level 16).
    # Their distance per count may be 15 % off, that is 1 um of 7: for steps that are measured in the picture anyway.
    levels = {level: entry for level, entry in bench.items() if level <= MOVE_SPEED}
    if not forth or set(forth) != set(back):
        raise ValueError("no counts for both directions")
    for key in forth:                          # text in the file and from the API
        level = int(key)
        if level in levels or level not in bench:
            raise ValueError(f"level {level} was not measured on the bench")
        entry = {}
        for way, n in (("scale", forth[key]), ("back", back[key])):
            if not math.isfinite(n) or n <= 0:
                raise ValueError(f"no usable count at level {level}")
            off = STROKE_MM / n / (DEFAULT_PULSE_MM * bench[level]["scale"]) - 1
            if not EDGE_OFF_MIN <= off <= EDGE_OFF_MAX:
                raise ValueError(f"level {level} is {off:+.0%} off the bench table, was something in the way?")
            entry[way] = STROKE_MM / n / pulse_mm
        levels[level] = {**entry, "speed": bench[level]["speed"] / bench[level]["scale"] * entry["scale"]}
    return levels


def load_xy_edges(path: str, bench, pulse_mm: dict):
    """({"X": {"entry": as saved, "levels"}, ...}, what is wrong or ""). Axes without usable counts are left out."""
    if not bench or not os.path.exists(path):
        return {}, ""
    edges, wrong = {}, []
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        entries = {ax: data[ax] for ax in ("X", "Y") if ax in data}
    except Exception as e:
        return {}, str(e) or type(e).__name__
    for ax, entry in entries.items():
        try:
            # The first version measured one direction. It counts for both, as then: X and Y keep place and scale until somebody presses Auto Zero.
            forth, back = (entry.get(way, entry.get("counts")) for way in ("forth", "back"))
            levels = edge_table(forth, back, bench[ax.lower()], pulse_mm[ax])
            edges[ax] = {"entry": {**entry, "date": str(entry["date"])}, "levels": levels}
        except Exception as e:
            wrong.append(f"{ax}: {e or type(e).__name__}")
    return edges, "; ".join(wrong)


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


class MovesNotedApi(StageApi):
    """Notes when each axis was last told to move, by hand or not. inf = being told right now."""
    # The bridge's answers for a command that never left it: it waited behind a call that hung (src/mcc4.js).
    NOT_SENT = ("MCC-4 helper is not running", "Cancelled by stop")

    def call(self, cmd, timeout=5.0, **args):
        if cmd not in ("moveTo", "moveBy", "hold", "go"):
            return super().call(cmd, timeout, **args)
        before, self.told[args["axis"]] = self.told[args["axis"]], math.inf
        sent = True
        try:
            return super().call(cmd, timeout, **args)
        except StageError as e:
            sent = not str(e).startswith(self.NOT_SENT)
            raise
        finally:
            self.told[args["axis"]] = time.monotonic() if sent else before

    def __init__(self, *args, **kwargs):
        self.told = dict.fromkeys("xyzr", 0.0)
        super().__init__(*args, **kwargs)


class PearlStageGUI(tk.Tk):
    def __init__(self, place=None):
        """place: from only_window"""
        super().__init__()
        self._place = place
        self.cfg = load_config(CONFIG_PATH)
        self._resend_speed = set()
        self._speed_bad = set()                # axes that did not take their speed
        try:
            self.levels = load_speed_calibration(os.path.join(BASE_DIR, SPEED_CAL_FILE))
        except Exception as e:  # a broken file must not hide the stages: fall back to level 24
            self.levels = None
            self._cal_problem = f"{SPEED_CAL_FILE} ignored ({e}); speed fixed at level {MOVE_SPEED}."
        self.bench = self.levels
        self.edges, problem = load_xy_edges(XY_EDGES_PATH, self.bench, self.cfg["pulse_mm"])     # axes whose edges were measured on the mounted stage
        if problem:
            self._cal_problem = f"{os.path.basename(XY_EDGES_PATH)} not used ({problem}). Run Auto Zero when the stage is clear."
        if self.edges:                         # only measured levels: any other would run with the bench scale, unnoticed
            self.levels = {**self.bench, **{ax.lower(): e["levels"] for ax, e in self.edges.items()}}
        self.speed_mm = self.cfg["speed_mm_s"]
        self.speed_range = None
        self._applied = {}
        self.pulse_mm = self.cfg["pulse_mm"]        # {"X": mm per level-24 count, "Y": ...}
        for ax in self.edges:                       # the margin may have been made wider since
            if self.cfg[f"limits_{ax.lower()}"]:
                lo, hi = self.cfg[f"limits_{ax.lower()}"]
                self.cfg[f"limits_{ax.lower()}"] = [max(lo, -self._edge_half(ax)), min(hi, self._edge_half(ax))]
        self.unit = tk.StringVar(value=self.cfg["units"] if self.cfg["units"] in UNITS else "mm")
        self.active = {
            "X": self.cfg["use_axes"] == 2 or self.cfg["single_axis"] == "X",
            "Y": self.cfg["use_axes"] == 2 or self.cfg["single_axis"] == "Y",
            "Z": self.cfg["zr_enabled"], "R": self.cfg["zr_enabled"],
        }
        self._range_dirty = False
        self._auto_zeroing = threading.Event()
        self._zero = {"state": ""}               # Auto Zero for the strip: "", "running", "done" or "stopped". Replaced whole, never changed
        self._zero_step = ""                     # what it does right now
        self._contact = False                  # positions are being read
        self.EXTENT = (-DEFAULT_PLOT_RANGE_MM, DEFAULT_PLOT_RANGE_MM) * 2
        self._status_msg = ""
        self._log_lines = queue.Queue()
        self._run = f"{time.time():.3f}"         # tells the recorder about a restart
        self._z_run = self._run                  # changes too when the Z/R controller restarts: heights before it are void
        self.stops = 0                           # every Stop, for other programs
        self._stop_gen = 0                       # Stops and releases; a remote step asked for before one is refused
        self._step_lock = threading.Lock()       # held while a remote step is sent. The window never waits for it
        self._halts = {"z": 0, "xy": 0}          # a go asked for before a halt is refused
        self._can_go, self._go_speed, self._unheard = False, 0.0, 0
        self._inputs, self._input_n = deque(maxlen=1000), 0
        self._input_lock = threading.Lock()
        self._pos_pulse = {"X": 0, "Y": 0, "Z": 0, "R": 0}
        self._busy = {"X": False, "Y": False, "Z": False, "R": False}
        self._read_ok = {"X": False, "Y": False, "Z": False, "R": False}   # the last read of the axis worked
        self._read_t = {"X": 0.0, "Y": 0.0, "Z": 0.0, "R": 0.0}   # when the last good read was asked for
        self._read_lock = threading.Lock()     # these four change together
        self._read_done = 0.0                  # when the last reading came in, good or not
        self._read_at = None                   # Unix time of the last read the controllers answered
        self._doubt = {}                       # Z or R -> (reading that is not believed yet, reads in a row, since)
        self._zr_good = None                   # the last read of both Z and R: when, where, was anything moving, which Stop was the last
        self._lost = None                      # while Z/R is away, or back and not checked yet: since, gone (a real loss), off, same
        self._motion = {"Z": {}, "R": {}}      # MCC-4 speed / accel parameters
        self._zr_gui_move = {"Z": False, "R": False}
        self._zr_steps, self._zr_wait = {}, set()   # steps not sent yet; axes that sent one just now
        self.conn = {"X": False, "Y": False, "Z": False, "R": False}
        self._xy_lock = threading.Lock()
        self._xy_saved, self._xy_last = load_xy_position(XY_POSITION_PATH)   # last: shown when not confirmed
        self._xy_save_failed = False
        self._xy_known = {"X": False, "Y": False}   # the API vouches for the position
        self._xy_lost = set()                       # position not confirmed since the last run
        self._xy_at_end = {"X": False, "Y": False}
        self._xy_zeroing = set()
        self._xy_restored = set()                   # first read since the start done
        self._remote_asked = queue.Queue()          # steps from other programs, run by the window's own thread
        self.api_state = {}
        self.mqtt, self._mqtt_t, self._mqtt_sent = None, 0.0, None
        self._key_jog, self._jog_restore, self._jog_speed = False, {}, 0.0

        # ---- Window ----
        self.title(self.cfg["title"])
        self.geometry("1040x850")
        self.minsize(1040, 850)
        self.configure(bg=T["bg"])
        if self.cfg["icon"] and os.path.exists(self.cfg["icon"]):
            try:
                self.iconbitmap(self.cfg["icon"])
            except Exception:
                pass

        # ---- State ----
        step = "100" if self.unit.get() == "\u00b5m" else "0.10"
        self.pos_var = {ax: tk.StringVar(value="N/A") for ax in ("X", "Y", "Z", "R")}
        self.rel_var = {ax: tk.StringVar(value=v) for ax, v in (("X", step), ("Y", step), ("Z", "0.010"), ("R", "1"))}
        self.speed_var = {ax: tk.StringVar() for ax in ("X", "Y", "Z", "R")}
        self.accel_var = {ax: tk.StringVar() for ax in ZR_AXES}
        self.entries = {}                      # (axis, "pos" | "rel" | "speed" | "accel") -> Entry
        self.jog_enabled = tk.BooleanVar(value=True)
        self.locked = tk.BooleanVar(value=False)
        # Another program may step these axes; off at every start. _remote_on: the same, for the API's threads.
        self.remote = {"X/Y": tk.BooleanVar(value=False), "Z/R": tk.BooleanVar(value=False)}
        self._remote_on = {"X/Y": False, "Z/R": False}
        self._remote_zr_t = 0.0
        self.kb_enabled = tk.BooleanVar(value=self.cfg["keyboard"] and keyboard is not None)
        # The switches; code reads cfg["mirror"], which other threads may use too.
        self.mirror_var = {ax: tk.BooleanVar(value=on) for ax, on in self.cfg["mirror"].items()}
        self._goto_thread = None
        self._goto_stop = threading.Event()
        self._lock_controls = []
        self.status_var = tk.StringVar(value="")

        # ---- Stage API: one bridge process owns every controller ----
        self.api = self._open_api()
        self._wanted = [ax for ax, on in self.conn.items() if on]     # these were there at the start: they have to come back
        self._away, self._api_tries, self._api_next = None, 0, 0.0    # see _watch_api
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
            self.log(f"[EDGES] {self._cal_problem}")
        if self._unmeasured():
            self.log(f"[EDGES] {self._unmeasured()}: distances and limits can be off by 10 % or more at some speeds")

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
    def _watch_api(self, good, mute):
        """After every read, by the thread that reads: a link program that is gone or hangs is ended and started again. good: the axes
        that could be read; mute: so often in a row there was no answer at all. On 29 Dec 2026 it stayed away for 168 and 47 s."""
        if all(ax in good for ax in self._wanted):
            self._away, self._api_tries = None, 0
            return
        now, tries = time.monotonic(), min(self._api_tries, 4)
        self._away = self._away or now
        why = ("has ended" if not self.api.alive else "does not answer" if mute >= API_MUTE else
               f"has not read {' and '.join(ax for ax in self._wanted if ax not in good)} for {now - self._away:.0f} s" if now - self._away > API_STUCK_S * 2 ** tries else "")
        if not why or now < self._api_next or self._closing.is_set():
            return
        self._api_tries += 1
        self.log(f"[API] the link program {why}: it is ended and started again")
        old = self.api
        old.kill()
        api = self._open_api(old)
        self._away, self._api_next = time.monotonic(), time.monotonic() + 5 * 2 ** tries
        if api is None:
            return
        self.api = api
        try:
            api.stop()                         # once more: each was stopped when it was opened
            for ax in ZR_AXES:                 # a z/go may have left its own speed there
                own = self._motion.get(ax) or {}
                if self.conn[ax] and own.get("speed") and own.get("accel"):
                    api.set_motion(ax.lower(), own["speed"], own["accel"])
        except StageError as e:
            self._report("After the new start of the link program", e)
        self._resend_speed.update(ax for ax in ("X", "Y") if self.conn[ax])

    def _open_api(self, old=None):
        """Start the API bridge and open every enabled axis. Never raises. old: the bridge that this one follows, in the same window."""
        try:
            node = find_node(self.cfg["node"])
            bridge = os.path.join(self.cfg["api_dir"], "bin", "stage-bridge.js")
            api = MovesNotedApi(node, bridge, on_event=self._on_api_event)
            if old:
                api.told.update(old.told)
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
                if saved and saved.get("edges", "") != self._edges_date(ax):
                    saved = None               # counted with another scale
                spec[k]["resume"] = ({f: saved.get(f) for f in ("raw", "pos", "level")}
                                     if saved and saved.get("port") == port else None)
                spec[k]["resumeTolerance"] = XY_RESUME_TOLERANCE
                spec[k]["mayHaveMoved"] = spec[k]["stopFirst"] = bool(old)        # it may still be on its way: stopped before Z/R is opened, which can take 20 s
                last = self._xy_last.get(ax)
                spec[k]["allowUnconfirmed"] = True
                spec[k]["lastPosition"] = last["pos"] if last and last["port"] == port else None
                if port.upper() in ("SIM", "SIM TIMED"):      # timed: a move takes as long as on the stage
                    spec[k]["simulate"] = {"timed": 1} if "TIMED" in port.upper() else {"busyPolls": 3}
                    if old and saved:          # a real controller keeps its counter
                        spec[k]["simulate"].update(position=saved["raw"], level=saved["level"], minusEnd=-10**7, plusEnd=10**7)
                else:
                    spec[k]["port"] = port
            mcc4 = None
            if self.cfg["zr_enabled"]:
                axes = {}
                for ax in ZR_AXES:
                    z = self.cfg["zr"][ax]
                    axes[ax.lower()] = {"index": z["index"], "pulsesPerUnit": ZR_PULSES_PER_UNIT,
                                        "limits": [round(v * ZR_PULSES_PER_UNIT) for v in z["limits"]]}
                mcc4 = {"axes": axes, "stopFirst": bool(old)}
                if self.cfg["zr_port"].upper() == "SIM":
                    mcc4["simulate"] = {"axes": {str(self.cfg["zr"][ax]["index"]): {"speed": self.cfg["zr"][ax]["speed"]}
                                                 for ax in ZR_AXES}}
                else:
                    mcc4.update(port=self.cfg["zr_port"], dll=self.cfg["zr_dll"],
                                python=self.cfg["zr_python"], pythonArgs=self.cfg["zr_python_args"])
            opened = api.open(spec, max_level=48 if self.levels else MOVE_SPEED, mcc4=mcc4)
        except Exception as e:
            self._set_status(f"Stage API not available: {e}")
            self.log(f"[API] not available: {e}")
            if "api" in locals():
                api.kill()
            return None
        problems = []
        self._can_go = bool(opened.get("go"))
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
            self.log(f"[API] {axis} lost contact: {msg.get('reason')}")
        elif ev == "stalled":
            self.log(f"[API] the link program stood still for {msg['ms'] / 1000:.1f} s: this PC is too busy")
        elif ev == "goHalted":
            self._unheard += bool(msg.get("again"))
            self._set_status(f"{axis} was halted: {msg.get('reason')}.")
            self.log(f"[REMOTE] {axis} was halted on its way: {msg.get('reason')}")
        elif ev == "reconnected":
            if axis in ("X", "Y"):
                self._resend_speed.add(axis)
            else:
                with self._read_lock:
                    self._lost = {**(self._lost or self._loss()), "gone": True, "same": 0}
            self._set_status(f"{axis}: reconnected. Check the position before moving.")
            self.log(f"[API] {axis} reconnected")
        elif ev == "positionLost" and axis in ("X", "Y"):
            self._xy_position_lost(axis)
        elif ev == "step":
            if self._goto_stop.is_set():       # this run started after the Stop: the Stop did not reach it
                threading.Thread(target=self._stop_xy, daemon=True).start()     # not here, this thread reads the answers
            steps = {"speed": "setting speed", "origin": "returning to origin",
                     "minus end": "measuring the - end", "plus end": "moving to the + end",
                     "center": "moving to the middle", "zero": "setting 0"}
            self._zero_step = f"{axis} {steps.get(msg['step'], msg['step'])}"
            self._set_status(f"Auto zero: {self._zero_step}...")

    # ---- X/Y position across restarts ----
    def _xy_position_lost(self, ax):
        self._xy_known[ax] = False
        self._xy_lost.add(ax)
        if self._zero["state"] == "done":        # "finished" must not stand there for a zero that is gone
            self._zero = {"state": ""}
        self._forget_xy(ax)
        self._set_status(f"{', '.join(sorted(self._xy_lost))}: last recorded position, not confirmed. "
                         "No travel limits: watch the stage. Run Auto Zero when it is clear.")
        self.log(f"[POSITION] {ax} not confirmed: showing the last recorded position, Auto Zero needed")

    def _write_xy(self):
        """Call with _xy_lock held."""
        try:
            save_xy_position(XY_POSITION_PATH, {**self._xy_saved, "last": self._xy_last})
            self._xy_save_failed = False
            return True
        except OSError as e:
            if not self._xy_save_failed:
                self.log(f"[POSITION] could not save X/Y: {e}")
            self._xy_save_failed = True
            return False

    def _forget_xy(self, ax):
        with self._xy_lock:
            old = self._xy_saved.pop(ax, None)
            if old is not None:
                self._xy_last[ax] = {"port": old["port"], "pos": old["pos"]}
            if old is not None and not self._write_xy():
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
            if st.get("busy") or ax in self._xy_zeroing:
                return
            estimate = st.get("estimate")
            if not tracking:
                if estimate:
                    last = {"port": self.cfg[f"port_{ax.lower()}"], "pos": estimate["pos"]}
                    if last != self._xy_last.get(ax):
                        old, self._xy_last[ax] = self._xy_last.get(ax), last
                        if not self._write_xy():   # try again at the next read
                            self._xy_last[ax] = old or {"port": "", "pos": 0.0}
                return
            self._xy_last.pop(ax, None)
            entry = {"port": self.cfg[f"port_{ax.lower()}"], "edges": self._edges_date(ax), **tracking}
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
        elif "not confirmed" in text:
            text = "position not confirmed, so 1 mm at most. Hold an arrow to go further, or run Auto Zero"
        elif "Jog needs speed level" in text:
            text = "too slow to hold while the position is not confirmed. Choose Speed 0.25 or more"
        elif text.endswith(NO_GO):
            text = "the controller did not start the move. The axis may be at its end, or something is in the way"
        self._set_status(f"{what}: {text}")
        self.log(f"[ERR] {what}: {text}")

    def _on_close(self):
        self._closing.set()
        if self._place:
            window_says(self._place, "closing")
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
    def _note(self, axis: str, action: str, text: str, value=None, unit="", kind="input"):
        """One entry for the recorder. value: X/Y in mm, Z in mm, R in degrees, signs as shown."""
        with self._input_lock:
            self._input_n += 1
            self._inputs.append(dict(n=self._input_n, time=time.time(), kind=kind, axis=axis, action=action,
                                     value=None if value is None else round(value, 6), unit=unit, text=text))

    def _shown(self, ax: str):
        """Position as shown, in mm or degrees; None = not connected or not readable now."""
        if not self.conn[ax] or not self._read_ok[ax]:
            return None
        if ax in ZR_AXES:
            return round(self._zr_pos(ax), 4)
        return round(self._sign(ax) * self._pos_pulse[ax] * self.pulse_mm[ax], 5)

    def _inputs_since(self, run: str, after: int) -> dict:
        """Entries later than number `after` of this run; another run gets all of them."""
        with self._input_lock:
            new = [e for e in self._inputs if run != self._run or e["n"] > after]
        return dict(run=self._run, inputs=new, position={ax: self._shown(ax) for ax in ("X", "Y", "Z", "R")},
                    unknown=[ax for ax in ("X", "Y") if self.conn[ax] and not self._xy_known[ax]])

    def log(self, msg: str):
        stamp = time.strftime("%Y-%m-%d %H:%M:%S")
        self._log_lines.put(f"{stamp}  {msg}")
        if not msg.startswith(("[MQTT]", "[LOG]")):
            self._note("", "", msg, kind="message")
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

    def _toggle_lock(self):
        self.locked.set(not self.locked.get())
        self._note("", "lock" if self.locked.get() else "unlock",
                   "Position locked (stops all axes)" if self.locked.get() else "Position unlocked")
        self._apply_lock_state()

    def _apply_lock_state(self):
        locked = self._is_locked()
        if locked:
            self._remote_off()
            self.stop_all()
        ui.paint_lock(self.lock_btn, locked)
        for w in self._lock_controls:
            w.configure(state="disabled" if locked else "normal")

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
        self._note(ax, "mirror", f"Mirror {ax} {'on' if self.cfg['mirror'][ax] else 'off'}")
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
        """Redraw the X-Y plot: Star's grid and axes, scaled to the travel limits."""
        self.EXTENT = self._plot_extent()
        x0, x1, y0, y1 = self.EXTENT
        c, lo, hi = self.canvas, PLOT_MARGIN, PLOT_PX - PLOT_MARGIN
        self._plot_scale = (hi - lo) / max(x1 - x0, y1 - y0)
        c.delete("all")
        for i in range(5):
            v = lo + i * (hi - lo) / 4
            c.create_line(v, lo, v, hi, fill=T["grid"])
            c.create_line(lo, v, hi, v, fill=T["grid"])
        cx, cy = self._to_canvas(*self._clamp_plot(0.0, 0.0))
        c.create_line(lo, cy, hi, cy, fill=ui.UI_BORDER)
        c.create_line(cx, lo, cx, hi, fill=ui.UI_BORDER)
        for x, y, text, anchor in ((hi - 4, cy - 10, "X", "e"), (cx + 10, lo + 4, "Y", "n"), (cx + 6, cy + 4, "0", "nw")):
            c.create_text(x, y, text=text, anchor=anchor, fill=ui.UI_FG, font=ui.font("coord"))
        self.point = c.create_oval(0, 0, 0, 0, fill=ui.ACTIVE_BG, outline=ui.UI_BORDER)
        self._place_point(getattr(self, "_drawn_point", None) or (0.0, 0.0))
        u, (_, fmt), name = self._u(), UNITS[self.unit.get()], self.unit.get()
        fmt = "{:+.2f}" if name == "mm" else "{:+.0f}"
        self.range_var.set("   ".join(f"{a} {fmt.format(p * u)} to {fmt.format(q * u)} {name}"
                                      for a, p, q in (("X", x0, x1), ("Y", y0, y1))))

    def _to_canvas(self, x: float, y: float):
        x0, x1, y0, y1 = self.EXTENT
        return (PLOT_PX / 2 + (x - (x0 + x1) / 2) * self._plot_scale,
                PLOT_PX / 2 - (y - (y0 + y1) / 2) * self._plot_scale)

    def _from_canvas(self, px: float, py: float):
        x0, x1, y0, y1 = self.EXTENT
        return ((px - PLOT_PX / 2) / self._plot_scale + (x0 + x1) / 2,
                (PLOT_PX / 2 - py) / self._plot_scale + (y0 + y1) / 2)

    def _place_point(self, xy_mm):
        self._drawn_point = xy_mm
        px, py = self._to_canvas(*xy_mm)
        self.canvas.coords(self.point, px - 4, py - 4, px + 4, py + 4)

    def _set_unit(self, new: str):
        old = self.unit.get()
        if new == old:
            return
        self.unit.set(new)
        self._note("", "unit", f"X/Y unit {new}")
        for ax in ("X", "Y"):
            try:
                step = float(self.rel_var[ax].get()) / UNITS[old][0] * UNITS[new][0]
                self.rel_var[ax].set(f"{step:.4f}".rstrip("0").rstrip(".") if new == "mm" else f"{step:g}")
            except ValueError:
                pass
        self._setup_axes()
        save_config_value(CONFIG_PATH, "Display", "units", "um" if new != "mm" else "mm")

    # ------------------------------------------------------------------
    # Layout
    # ------------------------------------------------------------------
    def _build_layout(self):
        """Global / X-Y and Z, R cards / Logger / status bar, as on Transfer Star."""
        main = tk.Frame(self, bg=T["bg"])
        main.pack(fill="both", expand=True, padx=4, pady=4)
        for col in (0, 1):
            main.grid_columnconfigure(col, weight=1, uniform="cards")
        main.grid_rowconfigure(4, weight=1)
        self._build_global(ui.card(main, row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4)))
        # Always there, so that no button moves when Auto Zero starts or ends.
        self.zero_strip = ui.label(ui.card(main, row=1, column=0, columnspan=2, sticky="ew", pady=(0, 4)), "", "label", True)
        self.zero_strip.pack(fill="x", ipady=3)
        self._build_xy(ui.card(main, row=2, column=0, rowspan=2, sticky="nsew", padx=(0, 2), pady=(0, 4)))
        self._build_z(ui.card(main, row=2, column=1, sticky="nsew", padx=(2, 0), pady=(0, 4)))
        self._build_r(ui.card(main, row=3, column=1, sticky="nsew", padx=(2, 0), pady=(0, 4)))
        self._build_logger(ui.card(main, row=4, column=0, columnspan=2, sticky="nsew"))

        tk.Frame(self, bg=T["border"], height=1).pack(fill="x")
        bar = ui.frame(self)
        bar.pack(fill="x")
        self.live_label = ui.label(bar, "", "small")
        self.live_label.pack(side="right", padx=14)
        self.status_label = ui.label(bar, "", "button", fg=T["text_dim"], textvariable=self.status_var, anchor="w")
        self.status_label.pack(side="left", fill="x", expand=True, padx=14, pady=3)
        self.bind_all("<Button-1>", self._leave_entry, add="+")

    def _leave_entry(self, event):
        """A click outside a field ends typing in it."""
        if not isinstance(event.widget, (tk.Entry, tk.Text)):
            self.focus_set()

    def _title(self, parent, text, help_title, help_text):
        row = ui.frame(parent)
        row.pack(fill="x", padx=8, pady=(6, 4))
        ui.label(row, text, "title", True).pack(side="left", padx=(0, 6))
        ui.button(row, "?", lambda: ui.popup(self, help_title, help_text), 2).pack(side="left")
        return row

    def _control(self, widget, *axes):
        """Off while locked; off for good if none of its axes is used."""
        if axes and not any(self.active[ax] for ax in axes):
            widget.configure(state="disabled")
        else:
            self._lock_controls.append(widget)
        return widget

    def _field(self, parent, ax, key, width, kind="table", on_enter=None):
        var = {"pos": self.pos_var, "rel": self.rel_var, "speed": self.speed_var, "accel": self.accel_var}[key][ax]
        e = self.entries[ax, key] = self._control(ui.entry(parent, var, width, kind), ax)
        e.bind("<Return>", lambda _e: on_enter(ax) if on_enter else self.focus_set())
        e.bind("<Escape>", lambda _e: self.focus_set())
        return e

    def _build_global(self, card):
        row = ui.frame(card)
        row.pack(fill="x", padx=8, pady=6)
        ui.label(row, "Global", "title", True).pack(side="left", padx=(0, 6))
        ui.button(row, "?", lambda: ui.popup(self, "Transfer Pearl Stage Control", (
            "Auto Zero: drives X and Y together from end to end and back at each fast speed, then once to the middle, and sets 0 "
            "there. About 3 minutes. Clear the stage first. From the known travel of 17.5 mm it learns the real distance at each "
            "speed and in each direction, and uses it at once. "
            "The strip below is orange while it runs, green when it has finished, and red if it was stopped.\n\n"
            "mm / \u00b5m: unit of the X and Y positions and steps.\n\n"
            "Hold to jog: on = holding an arrow, +, \u2212, Up or Down keeps moving until release; "
            "off = every press is one step.\n\n"
            "Remote X/Y, Remote Z/R: on = another program on this PC (flake search, alignment, pickup) may step these "
            "axes, inside the travel limits and in small steps. Lock and every Stop button switch both off.\n\n"
            "Position Unlock / Lock: Lock stops every axis and blocks all moves.\n\n"
            "Stop All: stops X, Y, Z and R, and cancels Auto Zero. It always works, locked or not.")), 2).pack(
            side="left", padx=(0, 8))
        self.autozero_btn = self._control(ui.button(row, "Auto Zero", self.auto_zero, 14), "X", "Y")
        self.autozero_btn.pack(side="left", padx=(0, 14))
        self.unit_btns = {}
        for name in UNITS:
            b = self.unit_btns[name] = ui.button(row, name, lambda n=name: self._set_unit(n), 4)
            b.pack(side="left", padx=(0, 4))

        def paint_units(*_):
            for name, b in self.unit_btns.items():
                ui.paint(b, name == self.unit.get())
        self.unit.trace_add("write", paint_units)
        paint_units()
        self._control(ui.toggle(row, "Hold to jog", self.jog_enabled, lambda: self._note(
            "", "setting", f"Hold to jog {'on' if self.jog_enabled.get() else 'off'}"), 12)).pack(side="left", padx=(10, 14))
        for pair, var in self.remote.items():
            self._control(ui.toggle(row, f"Remote {pair}", var, lambda p=pair: self._on_remote(p), 10), *pair.split("/")).pack(
                side="left", padx=(0, 4))
        ui.label(row, "Position").pack(side="left", padx=(8, 4))
        self.lock_btn = ui.button(row, "Unlock", self._toggle_lock, 7)
        self.lock_btn.pack(side="left")
        self.stop_btn = ui.stop_button(row, "Stop All", self._stop_all_button, 17, big=True)
        self.stop_btn.pack(side="right", padx=(16, 0))

    def _axis_table(self, parent, axes, accel):
        """Axis | Position | - | Relative | + | Speed (| Acc), as Star's axis table."""
        heads = ["Axis", "Position", "", "-", "Relative", "+", "", "Speed", ""] + (["Acc", ""] if accel else [])
        t = ui.frame(parent)
        t.pack(fill="x", padx=4, pady=(0, 6))
        for col, text in enumerate(heads):
            ui.label(t, text, "table", True, fg=T["text"]).grid(row=0, column=col, sticky="ew", padx=1, pady=(0, 1))
            t.grid_columnconfigure(col, weight=1 if text in ("Position", "Relative", "Speed", "Acc") else 0)
        for row, ax in enumerate(axes, start=1):
            xy = ax in ("X", "Y")
            unit = {"textvariable": self.unit} if xy else {"text": ZR_UNIT[ax]}
            rate = "mm" if xy else ZR_UNIT[ax]
            put = dict(row=row, sticky="ew", padx=1, pady=1)
            ui.label(t, ax, "table", True, fg=T["text"], width=3).grid(column=0, **put)
            self._field(t, ax, "pos", 9, on_enter=self._send_position).grid(column=1, **put)
            ui.label(t, **unit).grid(column=2, **put)
            for col, sgn, sym in ((3, -1, "-"), (5, +1, "+")):
                b = self._control(ui.button(t, sym, width=2), ax)
                b.grid(column=col, **put)
                if xy:
                    move = (sgn, 0) if ax == "X" else (0, -sgn)
                    self._tap_hold(b, lambda m=move: self._step_move(*m), lambda m=move: self._start_hold_xy(*m),
                                   self._release_xy)
                else:
                    self._tap_hold(b, lambda s=sgn, a=ax: self._zr_rel(a, s), lambda s=sgn, a=ax: self._zr_hold(a, s),
                                   lambda a=ax: self._zr_release(a))
            self._field(t, ax, "rel", 6).grid(column=4, **put)
            ui.label(t, **unit).grid(column=6, **put)
            self._field(t, ax, "speed", 6, on_enter=self._send_xy_speed if xy else self._zr_set_motion).grid(column=7, **put)
            ui.label(t, f"{rate}/s").grid(column=8, **put)
            if accel:
                self._field(t, ax, "accel", 6, on_enter=self._zr_set_motion).grid(column=9, **put)
                ui.label(t, f"{rate}/s\u00b2").grid(column=10, **put)

    def _build_xy(self, card):
        lo, hi = self.speed_range or (0, 0)
        self._title(card, "X / Y", "X / Y", (
            "Position: type a position and press Enter to go there. A red ? means it is the last recorded position, not confirmed. "
            "You can still move: hold an arrow, or steps up to 1 mm. There are no travel limits then, so watch the "
            "stage, and run Auto Zero when it is clear.\n\n"
            "Relative: the step of the - and + buttons and of the arrows. Click = one step, hold = move until release.\n\n"
            "Speed: X and Y share one speed. Type it in mm/s and press Enter, or use the Speed boxes. "
            "The controllers have fixed speed levels, so each axis shows the real speed it runs at.\n\n"
            "Plot: double-click to go there.\n\n"
            "Mirror: reverses the axis in the position, the plot and the arrows."))
        self._axis_table(card, ("X", "Y"), accel=False)

        row = ui.frame(card)
        row.pack(pady=(2, 8))
        plot = ui.frame(row)
        plot.grid(row=0, column=0, padx=(0, 22))
        ui.label(plot, "X-Y Coordinate", "coord", anchor="w").pack(fill="x", pady=(0, 4))
        self.canvas = tk.Canvas(plot, width=PLOT_PX, height=PLOT_PX, bg=ui.UI_BG, highlightthickness=1,
                                highlightbackground=ui.UI_BORDER)
        self.canvas.pack()
        self.canvas.bind("<Double-Button-1>", self._on_plot_double_click)
        self.range_var = tk.StringVar()
        ui.label(plot, "", "small", fg=T["text_dim"], textvariable=self.range_var).pack(pady=(3, 0))
        self._setup_axes()

        pad = ui.frame(row)
        pad.grid(row=0, column=1)
        for r, line in enumerate(("\u2196\u2191\u2197", "\u2190 \u2192", "\u2199\u2193\u2198")):
            for c, sym in enumerate(line):
                dx, dy = c - 1, r - 1
                if not (dx or dy):
                    continue
                b = ui.button(pad, sym, width=3)
                b.configure(font=ui.font("title", True), height=2)
                b.grid(row=r, column=c, padx=2, pady=2)
                if (dx and not self.active["X"]) or (dy and not self.active["Y"]):
                    b.configure(state="disabled")
                    continue
                self._control(b)
                self._tap_hold(b, lambda dx=dx, dy=dy: self._step_move(dx, dy),
                               lambda dx=dx, dy=dy: self._start_hold_xy(dx, dy), self._release_xy)

        row = ui.frame(card)
        row.pack(fill="x", padx=8, pady=(4, 6))
        ui.label(row, "Speed").pack(side="left", padx=(0, 6))
        self.speed_boxes = {}
        for v in SPEED_BOXES:
            if self.speed_range and lo <= v <= hi:
                b = self._control(ui.button(row, f"{v:.2f}", lambda v=v: self._set_xy_speed(v), 5, height=2), "X", "Y")
                b.pack(side="left", padx=(0, 4))
                self.speed_boxes[v] = b
        ui.stop_button(row, "Stop", self._stop_xy_button, 13, big=True, height=2).pack(side="right")

        row = ui.frame(card)
        row.pack(fill="x", padx=8, pady=(4, 8))
        ui.label(row, "Mirror").pack(side="left", padx=(0, 6))
        for ax in ("X", "Y"):
            self._control(ui.toggle(row, ax, self.mirror_var[ax], lambda ax=ax: self._on_mirror(ax), 5), ax).pack(
                side="left", padx=(0, 4))
        self.gozero_btn = self._control(ui.button(row, "Go to 0", self._ask_go_to_zero, 10), "X", "Y")
        self.gozero_btn.pack(side="right")
        self._show_speed()

    def _build_z(self, card):
        lo, hi = self.cfg["zr"]["Z"]["limits"]
        body = ui.frame(card)
        body.pack(fill="both", expand=True)
        self._title(body, "Z", "Z (stamp height)", (
            "Position: type a height and press Enter to go there.\n\n"
            "Up / Down: click = one Relative step, hold = move at Speed until release.\n\n"
            "Speed, Acc: type a value and press Enter. Defaults restores the values in config.ini.\n\n"
            f"Height: the line shows Z between its limits, {lo:g} and {hi:g} mm.\n\n"
            "Keyboard Z: the Ctrl and NumLock shortcuts, which also work while another program is in front."))
        mid = ui.frame(body)
        mid.pack(fill="both", expand=True, padx=8)
        mid.grid_columnconfigure(1, weight=1)
        values = ui.frame(mid)
        values.grid(row=0, column=0, sticky="nw")
        for r, (text, key, unit, width, enter) in enumerate((
                ("Position", "pos", "mm", 10, self._send_position), ("Relative", "rel", "mm", 8, None),
                ("Speed", "speed", "mm/s", 8, self._zr_set_motion), ("Acc", "accel", "mm/s\u00b2", 8, self._zr_set_motion))):
            ui.label(values, text, width=9, anchor="w").grid(row=r, column=0, sticky="w", pady=3)
            self._field(values, "Z", key, width, "focus", enter).grid(row=r, column=1, sticky="w", padx=(0, 6), pady=3)
            ui.label(values, unit, anchor="w").grid(row=r, column=2, sticky="w", pady=3)
        gauge = ui.frame(mid)
        gauge.grid(row=0, column=1, sticky="n")
        ui.label(gauge, "Height", "coord").pack()
        self.height_canvas = tk.Canvas(gauge, width=90, height=112, bg=T["panel"], highlightthickness=0, bd=0)
        self.height_canvas.pack()
        self._drawn_z = None
        btns = ui.frame(mid)
        btns.grid(row=0, column=2, sticky="ne")
        for text, sgn in (("Up", +1), ("Stop", 0), ("Down", -1)):
            if sgn:
                b = self._control(ui.button(btns, text, width=8, height=2), "Z")
                self._tap_hold(b, lambda s=sgn: self._zr_rel("Z", s), lambda s=sgn: self._zr_hold("Z", s),
                               lambda: self._zr_release("Z"))
            else:
                b = ui.stop_button(btns, text, lambda: self._zr_stop_button("Z"), 8, height=2)
            b.pack(fill="x", pady=(0, 4))
        row = self._zr_bottom(body, "Z")
        self.kb_btn = ui.toggle(row, "Keyboard Z", self.kb_enabled, lambda: self._note(
            "Z", "setting", f"Keyboard Z {'on' if self.kb_enabled.get() else 'off'}"), 11)
        self.kb_btn.pack(side="left", padx=(0, 4))
        if keyboard is None:
            self.kb_btn.configure(state="disabled", text="No keyboard")
        else:
            self._control(self.kb_btn, "Z")
        ui.button(row, "?", self._show_keys, 2).pack(side="left")

    def _build_r(self, card):
        lo, hi = self.cfg["zr"]["R"]["limits"]
        self._title(card, "R", "R (rotation)", (
            "Position: type an angle and press Enter to go there.\n\n"
            "- / +: click = one Relative step, hold = move at Speed until release.\n\n"
            "Speed, Acc: type a value and press Enter. Defaults restores the values in config.ini.\n\n"
            f"Limits: {lo:g} to {hi:g}\u00b0."))
        self._axis_table(card, ("R",), accel=True)
        row = self._zr_bottom(card, "R")
        ui.stop_button(row, "Stop", lambda: self._zr_stop_button("R"), 10).pack(side="left")

    def _zr_bottom(self, parent, ax):
        row = ui.frame(parent)
        row.pack(fill="x", side="bottom", padx=8, pady=(4, 8))
        self._control(ui.button(row, "Go to 0", lambda: self._zr_home(ax), 10), ax).pack(side="right")
        self._control(ui.button(row, "Defaults", lambda: self._zr_defaults(ax), 10), ax).pack(side="right", padx=(0, 4))
        return row

    def _draw_height(self, z):
        """Z between its limits; z None = not connected."""
        self._drawn_z = z
        lo, hi = self.cfg["zr"]["Z"]["limits"]
        c, x, top, bottom = self.height_canvas, 32, 6, 106
        c.delete("all")
        c.create_rectangle(x - 3, top, x + 3, bottom, fill=ui.UI_BG, outline=ui.UI_BORDER)
        for y, v in ((top + 2, hi), (bottom - 2, lo)):
            c.create_text(x + 18, y, text=f"{v:g}", anchor="w", fill=T["text_dim"], font=ui.font("small"))
        if z is not None:
            y = bottom - (max(lo, min(hi, z)) - lo) / (hi - lo) * (bottom - top)
            c.create_line(x - 12, y, x + 12, y, fill=ui.ACTIVE_BG, width=2)

    def _build_logger(self, card):
        ui.label(card, "Logger", "title", True, anchor="w").pack(fill="x", padx=8, pady=(6, 4))
        top = ui.frame(card)
        top.pack(fill="x", padx=8, pady=(0, 6))
        top.grid_columnconfigure(1, weight=1)
        ui.label(top, "Path", fg=T["text_dim"]).grid(row=0, column=0, padx=(0, 6))
        self.log_path_var = tk.StringVar(value=self.cfg["log_root"])
        e = ui.entry(top, self.log_path_var, 80, "label")
        e.grid(row=0, column=1, sticky="ew", padx=(0, 6))
        e.bind("<Return>", lambda _e: self.focus_set())
        e.bind("<FocusOut>", lambda _e: self._set_log_root(self.log_path_var.get()))
        ui.button(top, "Browse", self._browse_log_root, 7).grid(row=0, column=2)
        self.log_box = tk.Text(card, height=3, wrap="word", bg=ui.UI_BG, fg=ui.UI_FG, font=ui.font("small"), state="disabled")
        self.log_box.pack(fill="both", expand=True, padx=8, pady=(0, 8))

    def _browse_log_root(self):
        path = filedialog.askdirectory(initialdir=self.cfg["log_root"], title="Folder for the log files")
        if path:
            self._set_log_root(path)

    def _set_log_root(self, path):
        path = path.strip()
        if path and path != self.cfg["log_root"]:
            self.cfg["log_root"] = path
            save_config_value(CONFIG_PATH, "Status", "log_root", path.replace("%", "%%"))
            self.log(f"[LOG] folder {path}")
        self.log_path_var.set(self.cfg["log_root"])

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
        ui.popup(self, "Keyboard Z (works in any window)", (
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
    def _xy_blocked(self) -> bool:
        """Locked, or Auto Zero is running (a move would cancel it half way)."""
        if self._is_locked():
            return True
        if self._auto_zeroing.is_set():
            self._set_status("Auto Zero is running. Press Stop to cancel it.")
            return True
        return False

    def _on_plot_double_click(self, event):
        x, y = self._from_canvas(event.x, event.y)
        if self._clamp_plot(x, y) != (x, y):   # outside the travel
            return
        doubt = self._not_confirmed("X", "Y")
        if doubt and not messagebox.askyesno("Confirm move", "Move X and Y there?" + doubt):
            return
        if not self._xy_blocked():
            for ax, v in (("X", x), ("Y", y)):
                if self.conn[ax]:
                    self._note(ax, "go to", f"{ax} go to {self._xy_text(v)} (plot double-click)", v, "mm")
        self.goto_xy_mm(self._sign("X") * x, self._sign("Y") * y)

    def _xy_text(self, mm: float) -> str:
        factor, fmt = UNITS[self.unit.get()]
        return f"{fmt.format(mm * factor)} {self.unit.get()}"

    @staticmethod
    def _number(text: str):
        try:
            v = float(text.replace("?", "").strip())
            return v if math.isfinite(v) else None
        except ValueError:
            return None

    def _send_position(self, ax):
        """Enter in a Position field: confirm, then go there."""
        value = self._number(self.pos_var[ax].get())
        xy = ax in ("X", "Y")
        try:
            if not self.conn[ax] or (self._xy_blocked() if xy else self._is_locked()):
                return
            if value is None:
                return self._set_status(f"{ax}: that position is not a number.")
            unit = self.unit.get() if xy else ZR_UNIT[ax]
            if not xy and value != self._zr_clamp(ax, value):
                lo, hi = self.cfg["zr"][ax]["limits"]
                return self._set_status(f"{ax}: {value:g} is outside {lo:g} to {hi:g} {unit}, not moved.")
            if not messagebox.askyesno("Confirm move", f"Move {ax} to {value:g} {unit}?{self._not_confirmed(ax)}"):
                return
            self._note(ax, "go to", f"{ax} go to {value:g} {unit} (typed)", value / self._u() if xy else value,
                       "mm" if xy else unit)
            if xy:
                mm = self._sign(ax) * value / self._u()
                self.goto_xy_mm(mm if ax == "X" else None, mm if ax == "Y" else None)
            elif self._zr_ok(ax):
                self._zr_move_to(ax, value, "ABS")
        finally:
            self.focus_set()   # show the live position again

    def _not_confirmed(self, *axes) -> str:
        """Warning for a move to a position that is not confirmed."""
        bad = [ax for ax in axes if ax in ("X", "Y") and self.conn[ax] and not self._xy_known[ax]]
        return f"\n\nThe position of {' and '.join(bad)} is not confirmed: watch the stage." if bad else ""

    def _ask_go_to_zero(self):
        if not self._xy_blocked() and messagebox.askyesno("Confirm move", "Move X and Y to 0?" + self._not_confirmed("X", "Y")):
            self._note("X/Y", "go to", "X/Y go to 0 (button)", 0.0, "mm")
            self.go_to_zero()

    def go_to_zero(self):
        self.goto_xy_mm(0.0, 0.0)

    def goto_xy_mm(self, x_mm, y_mm):
        """Motor position in mm; None = leave that axis alone."""
        if self._xy_blocked():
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
            if self.conn[ax] and mm is not None:
                try:
                    self.api.move_to(ax.lower(), round(mm / self.pulse_mm[ax]) * self.pulse_mm[ax])
                except StageError as e:
                    self._report(f"Go to {ax}", e)

    def _get_step_mm(self, ax: str) -> float:
        v = self._number(self.rel_var[ax].get())
        return v / self._u() if v and v > 0 else 0.0

    def _step_move(self, dx: int, dy: int):
        if self._xy_blocked():
            return
        for ax, direction in self._motor_dirs(dx, dy):
            pulses = round(self._get_step_mm(ax) / self.pulse_mm[ax])
            if not pulses:
                self._set_status(f"{ax}: Relative must be a number above 0.")
                continue
            step = direction * self._sign(ax) * self._get_step_mm(ax)
            self._note(ax, "step", f"{ax} step {self._xy_text(step)}", step, "mm")
            try:
                self.api.move_by(ax.lower(), direction * pulses * self.pulse_mm[ax])
            except StageError as e:
                self._report(f"Step {ax}", e)

    def _start_hold_xy(self, dx: int, dy: int):
        if self._xy_blocked():
            return
        for ax, direction in self._motor_dirs(dx, dy):
            speed = (self._applied.get(ax) or {}).get("mmPerSec") or 0.0
            shown = direction * self._sign(ax)
            self._note(ax, "hold", f"{ax} hold {'+' if shown > 0 else '-'} at {speed:.3f} mm/s", shown * speed, "mm/s")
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

    def _release_xy(self):
        self._count_stop(release=True)
        self._note("X/Y", "release", "X/Y released (stops)")
        self._stop_xy()

    def _stop_xy_button(self):
        self._count_stop()
        self._remote_off()
        self._note("X/Y", "stop", "Stop X/Y (button)")
        self._stop_xy()
        self.log("[STOP] X/Y")

    # ---- steps asked for by another program (/api/v1/command) ----
    def _on_remote(self, pair, halt=True):
        """halt=False: a Stop follows right away, and nothing may hold it up."""
        with self._input_lock:
            on = bool(self.remote[pair].get())
            if on and pair == "Z/R" and self._z_run != self._run and time.time() - float(self._z_run) < 1:
                on = False             # clicked before a restart of the controller could be seen
            self._remote_on[pair] = on
        if not on:
            self.remote[pair].set(False)
            if halt and self._can_go:                    # a long way must not go on with Remote off
                threading.Thread(target=self._remote_watch, args=("z" if pair == "Z/R" else "xy", "halt"), daemon=True).start()
        self._note(pair, "setting", f"Remote {pair} {'on' if on else 'off'}")
        self.log(f"[REMOTE] {pair} {'on: another program may step them' if on else 'off'}")

    def _remote_off(self):
        for pair, on in self._remote_on.items():
            if on:
                self.remote[pair].set(False)
                self._on_remote(pair, halt=False)

    def _count_stop(self, release=False):
        """Before every Stop or release: remote steps asked for until now are refused."""
        with self._input_lock:
            self._stop_gen += 1
            self.stops += not release

    def _unread(self) -> str:
        """The axes in use that cannot be read now, or ''."""
        return " and ".join(ax for ax, ok in self._read_ok.items() if self.active[ax] and not (ok and self.conn[ax]))

    def _moving(self, ax) -> bool:
        """Seen moving, or told to move after the last read was asked for."""
        return self._busy[ax] or bool(self.api) and self.api.told[ax.lower()] >= self._read_t[ax]

    @staticmethod
    def _loss() -> dict:
        return dict(since=time.monotonic(), gone=False, off=False, same=0)

    def _checking(self) -> bool:
        """Z/R was lost, and it is not known yet whether its heights still hold."""
        lost = self._lost
        return bool(lost and lost["gone"] and not lost["off"])

    def _watch_link(self, t, gen, good):
        """After every read, before it is published. good: the axes that could be read, asked for at t; gen: _stop_gen then.
        After a lost link Remote Z/R stays on only if Z and R read the same as before, neither was moving and nobody pressed Stop."""
        at = {ax: good[ax]["position"] for ax in ZR_AXES if ax in good}
        whole, before = all(ax in at or not self.conn[ax] for ax in ZR_AXES), self._checking()
        with self._read_lock:
            if self._lost is None and not whole:
                self._lost = self._loss()
            lost = self._lost
            if lost and not lost["gone"]:
                if whole:                      # a short one
                    lost = self._lost = None
                elif time.monotonic() - lost["since"] > ZR_LOST_S:
                    lost["gone"] = True
            if lost is None:
                # Only Z and R: X and Y may be on a long way, and that says nothing about the heights.
                self._zr_good = dict(t=t, gen=gen, at=at, busy=any(good[ax].get("busy") for ax in at))
        if lost is None or not lost["gone"]:
            return
        if not before and self._checking():
            self.log(f"[POSITION] Z/R could not be read for {ZR_LOST_S:g} s")
        if not lost["off"]:
            why = self._why_off(lost, at)
            if why:
                self._zr_restarted()
                self.log(f"[POSITION] Z/R was lost, {why}: Remote Z/R is off. Check the height")
        lost["same"] = lost["same"] + 1 if whole else 0
        if whole and (lost["off"] or lost["same"] >= ZR_SAME_READS):
            if not lost["off"]:
                self._set_status("Z/R is back and reads the same as before.")
                self.log(f"[POSITION] Z/R is back and read the same as before {ZR_SAME_READS} times: its heights still hold")
            self._lost = None

    def _why_off(self, lost, at) -> str:
        """Why the heights from before the loss cannot be trusted, or ''. at: what could be read now."""
        before = self._zr_good
        if before is None or not any(before["at"].values()):
            return "and a restart could not be told from it (Z and R were 0)"
        if before["busy"] or any(self.api.told[ax.lower()] >= before["t"] for ax in ZR_AXES):
            return "with a move under way"
        if self._stop_gen != before["gen"]:
            return "and Stop, Lock or a release came meanwhile"
        if time.monotonic() - lost["since"] > ZR_AWAY_MAX_S:
            return f"for more than {ZR_AWAY_MAX_S:g} s"
        for ax, pulses in at.items():
            old = before["at"].get(ax)
            if old is None or abs(pulses - old) > 1:
                return f"{ax} reads {pulses / ZR_PULSES_PER_UNIT:+.4f} now" + ("" if old is None else f" instead of {old / ZR_PULSES_PER_UNIT:+.4f}")
        return ""

    def _zr_restarted(self):
        """The Z/R controller may count from another zero now. Any thread; update_positions repaints the switch."""
        if self._lost:
            self._lost["off"] = True
        with self._input_lock:
            self._z_run = f"{time.time():.3f}"
            self._remote_on["Z/R"] = False
        self._count_stop()

    def _remote_axes(self) -> list:
        return [ax for pair, on in self._remote_on.items() if on for ax in pair.split("/")]

    def _remote_status(self) -> dict:
        """Readout and limits as shown in this window, in mm (R in degrees)."""
        data, limits = {}, {}
        with self._read_lock:
            ok, read_at = self._contact and not self._unread() and not self._checking(), self._read_at
            for ax in ("X", "Y", "Z", "R"):
                data[f"{ax}_position"], data[f"{ax}_busy"] = self._shown(ax), self._moving(ax)
        for ax in ZR_AXES:
            limits[ax] = list(self.cfg["zr"][ax]["limits"])
        for ax in ("X", "Y"):
            pulses = self.cfg.get(f"limits_{ax.lower()}")
            limits[ax] = sorted(round(self._sign(ax) * p * self.pulse_mm[ax], 4) for p in pulses) if pulses else None
        return dict(ok=ok, device_id="onway_transfer_stage_pearl",
                    timestamp=time.time(), read_at=read_at, auto_zero=self._zero_state(), run=self._run, z_run=self._z_run, stops=self.stops,
                    remote_control_enabled=bool(self._remote_axes()), remote_axes=self._remote_axes(),
                    max_step=REMOTE_MAX_STEP, max_down=REMOTE_MAX_DOWN_MM,
                    z_go=Z_GO_FASTEST if self._can_go and self.conn["Z"] else None, xy_go=self._can_go, unheard=self._unheard,
                    xy_speed=self._speed_status() if self.speed_range else None,
                    data=data, limits=limits, unknown=[ax for ax in ("X", "Y") if self.conn[ax] and not self._xy_known[ax]])

    def _speed_status(self) -> dict:
        """set: as asked. real: what each axis runs at, by its level; not_measured: those whose level Auto Zero has not measured."""
        real = {ax: a for ax, a in self._applied.items() if a and a.get("mmPerSec")}
        return dict(set=None if self._speed_bad else self.speed_mm, range=self.speed_range, real={ax: round(a["mmPerSec"], 4) for ax, a in real.items()},
                    level={ax: a["level"] for ax, a in real.items()}, not_measured=[ax for ax, a in real.items() if a["level"] < MOVE_SPEED or ax not in self.edges])

    def _remote_command(self, command: str, body: dict):
        """Called by the API's threads -> (http code, answer)."""
        if command == "stop_all" or command == "axis/stop":       # at once, and also when remote is off
            self._note("", "stop", "Stop (remote)")
            error = self.stop_all()
            # The window may have been sending a step just then: once more, behind it.
            if self._step_lock.acquire(timeout=1.0):
                try:
                    error = self._send_stop()
                finally:
                    self._step_lock.release()
            else:
                error = "a step is still being sent, it may move before it is stopped"
            return (502 if error else 200), dict(ok=not error, accepted=not error, command=command, error=error)
        if command in ("z/alive", "xy/alive", "z/halt", "xy/halt"):              # at once too: they do not wait for the window
            error = self._remote_watch(*command.split("/"))
            return (502 if error else 200), dict(ok=not error, accepted=not error, command=command, error=error)
        if command not in ("axis/rel", "axis/abs", "xy/speed", "z/go", "xy/go"):
            return 404, dict(ok=False, accepted=False, command=command, error="unknown command")
        # taken: by the window to make the step, or by this thread to drop it, whoever comes first
        ask = dict(command=command, body=body, gen=self._stop_gen, halts=dict(self._halts), done=threading.Event(), taken=threading.Lock(), reply=None)
        self._remote_asked.put(ask)
        if not ask["done"].wait(REMOTE_WAIT_S):
            what, then = ("speed", "change") if command == "xy/speed" else ("step", "move")
            why = (f"the stage window is busy, {what} dropped" if ask["taken"].acquire(blocking=False)
                   else f"the {what} is not confirmed, it may still {then}")
            return 503, dict(ok=False, accepted=False, command=command, error=why)
        error = ask["reply"]
        return (200 if not error else 409), dict(ok=not error, accepted=not error, command=command, error=error or "")

    def _drain_remote(self):
        try:
            while True:
                ask = self._remote_asked.get_nowait()
                if ask["command"] != "xy/speed" and time.monotonic() - self._read_done > REMOTE_READ_S:
                    # A controller may be hanging right now, and what is shown may be old. Its next reading tells; without
                    # one the request ends by itself after REMOTE_WAIT_S, and nothing was sent.
                    if not ask["taken"].locked():
                        self._remote_asked.put(ask)
                    break
                if ask["taken"].acquire(blocking=False):
                    try:
                        ask["reply"] = (self._remote_speed(ask["body"]) if ask["command"] == "xy/speed"
                                        else self._remote_go(ask["command"][:-3], ask["body"], ask["gen"], ask["halts"])
                                        if ask["command"].endswith("/go") else self._remote_step(ask["command"], ask["body"], ask["gen"]))
                    except Exception as e:
                        ask["reply"] = str(e) or type(e).__name__
                    ask["done"].set()
        except queue.Empty:
            pass
        if not self._closing.is_set():
            self.after(20, self._drain_remote)

    def _remote_step(self, command, body, gen) -> str:
        """Start one step. gen: _stop_gen when it was asked for. Returns why not, or ''."""
        ax, key = body.get("axis"), "delta" if command == "axis/rel" else "position"
        value, unit = body.get(key), "deg" if body.get("axis") == "R" else "mm"
        if ax not in REMOTE_MAX_STEP:
            return "axis must be X, Y, Z or R"
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
            return f"{key} must be a number, in {unit}"
        why, here = self._remote_may(ax, gen)
        if why:
            return why
        step = value if key == "delta" else value - here
        most = REMOTE_MAX_DOWN_MM if ax == "Z" and step < 0 else REMOTE_MAX_STEP[ax]
        if abs(step) > most + 1e-9:
            return f"one step of {ax}{' down' if ax == 'Z' and step < 0 else ''} is at most {most:g} {unit}"
        text = self._xy_text(step) if ax not in ZR_AXES else f"{step:+.4f} {ZR_UNIT[ax]}"
        return self._remote_send(ax, here, step, gen, lambda: self._note(ax, "step", f"{ax} step {text} (remote)", step, ZR_UNIT.get(ax, "mm")),
                                 lambda mm: self.api.move_to(ax.lower(), mm) if ax in ZR_AXES else self.api.move_by(ax.lower(), mm))

    def _remote_go(self, pair, body, gen, halts) -> str:
        """Start one long move of Z, X or Y, see the top of this file. Returns why not, or ''."""
        ax, to, speed, alive = "Z" if pair == "z" else body.get("axis"), body.get("position"), body.get("speed"), body.get("alive_s", 1.0)
        if ax not in ("X", "Y", "Z"):
            return "axis must be X or Y"
        for name, value in (("position", to), ("alive_s", alive), *([("speed", speed)] if ax == "Z" else [])):
            if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
                return f"{name} must be a number"
        if not GO_ALIVE_S[0] <= alive <= GO_ALIVE_S[1]:
            return f"alive_s must be {GO_ALIVE_S[0]:g} to {GO_ALIVE_S[1]:g}"
        if not self._can_go:
            return "the link program (onway-3-axis-long-range) is too old for this"
        why, here = self._remote_may(ax, gen)
        if why:
            return why
        if self._halts[pair] != halts[pair]:
            return "halted before it began"
        way = to - here
        if ax == "Z":
            most = Z_GO_FASTEST["up" if way > 0 else "down"]
            if not Z_GO_SLOWEST <= speed <= most:
                return f"Z {'up' if way > 0 else 'down'} goes at {Z_GO_SLOWEST:g} to {most:g} mm/s"
            self._go_speed = speed
        error = self._remote_send(ax, here, way, gen, lambda: self._note(ax, "go to", f"{ax} go to {to:+.4f} mm" + (f" at {speed:g} mm/s" if ax == "Z" else "") + " (remote)", to, "mm"),
                                  lambda _: self.api.go(ax.lower(), to if ax == "Z" else round(self._sign(ax) * to / self.pulse_mm[ax]) * self.pulse_mm[ax],
                                                        alive, speed if ax == "Z" else None))
        if self._halts[pair] != halts[pair]:     # it may have come before the move: once more
            return self._remote_watch(pair, "halt") or error or "halted before it began"
        return error

    def _remote_watch(self, pair, what) -> str:
        """alive or halt for z or xy, from any thread, past the window. Returns what went wrong, or ''."""
        if what == "halt":
            with self._input_lock:
                self._halts[pair] += 1
        axes = [ax.lower() for ax in pair.upper() if self.conn[ax]]
        if not self.api or not self._can_go or not axes:
            return "nothing can be on its way"
        try:
            self.api.heard(axes) if what == "alive" else self.api.halt(axes)
            return ""
        except StageError as e:
            return str(e)

    def _remote_may(self, ax, gen) -> tuple:
        """-> (why another program may not move this axis now, or '', where it is as shown). gen: _stop_gen when it was asked for."""
        with self._read_lock:
            here, unread, moving = self._shown(ax), self._unread(), [a for a in REMOTE_MAX_STEP if self._moving(a)]
        return self._remote_why(ax, gen, here, unread, moving), here

    def _remote_why(self, ax, gen, here, unread, moving) -> str:
        if ax not in self._remote_axes():
            return f"Remote {'Z/R' if ax in ZR_AXES else 'X/Y'} is off in the stage window"
        if self._is_locked() or self._auto_zeroing.is_set():
            return "the stage is locked or Auto Zero is running"
        if self._stop_gen != gen:              # first: right after a Stop, X and Y cannot be read for a moment
            return "stopped before the step was made"
        if unread:
            return f"{unread} cannot be read: no remote steps until that works again"
        if self._checking():
            return "Z/R was lost and is back, its place is being checked: no remote steps yet, ask again"
        if here is None or not self._contact:
            return f"{ax} is not connected"
        if ax not in ZR_AXES and (not self._xy_known[ax] or not self.cfg.get(f"limits_{ax.lower()}")):
            return f"the position of {ax} is not confirmed: run Auto Zero"
        if moving:
            return f"{' and '.join(moving)} still moving"
        if ax in ZR_AXES and (time.monotonic() - self._remote_zr_t < REMOTE_ZR_GAP_S or ax in self._zr_wait):
            return "too soon after the last step of Z or R"
        return ""

    def _remote_send(self, ax, here, step, gen, note, send) -> str:
        """Send a move over `step` as shown, from `here`. send(mm): the place for Z and R, the way for X and Y, in whole pulses."""
        unit = "deg" if ax == "R" else "mm"
        size = 1 / ZR_PULSES_PER_UNIT if ax in ZR_AXES else self.pulse_mm[ax]
        if not round(step / size):
            return "the step is 0"
        lo, hi = self._remote_status()["limits"][ax]
        if not lo <= here + step <= hi:
            return f"outside the travel limits of {ax} ({lo:g} to {hi:g} {unit})"
        if not self._step_lock.acquire(blocking=False):              # a Stop is being sent
            return "stopped before the step was made"
        try:
            if self._stop_gen != gen:
                return "stopped before the step was made"
            note()
            error = ""
            try:
                if ax in ZR_AXES:
                    self._remote_zr_t = time.monotonic()
                    send(round((here + step) * ZR_PULSES_PER_UNIT) / ZR_PULSES_PER_UNIT)
                else:
                    send(round(step * self._sign(ax) / size) * size)
            except StageError as e:
                self._report(f"Remote step {ax}", e)
                error = str(e)                       # as it came: auto-transfer knows an axis at its end by "NG to G:"
            if self._stop_gen != gen:                # that Stop may have come before the step: once more
                error = "stopped during the step"
                try:
                    self.api.stop(ax.lower())
                except StageError as e:
                    self._report(f"Stop {ax}", e)
                    error += f", and stopping {ax} again failed: {e}"
            return error
        finally:
            self._step_lock.release()

    def _remote_speed(self, body) -> str:
        """Set the speed of X and Y, as a click on a Speed box does. Returns why not, or ''."""
        value = body.get("speed")
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
            return "speed must be a number, in mm/s"
        if "X" not in self._remote_axes():
            return "Remote X/Y is off in the stage window"
        if self._is_locked() or self._auto_zeroing.is_set():
            return "the stage is locked or Auto Zero is running"
        if not (self.conn["X"] and self.conn["Y"]):
            return "X or Y is not connected"
        if not self.speed_range:
            return f"X/Y speed is fixed (no {SPEED_CAL_FILE})"
        lo, hi = self.speed_range
        if not lo <= value <= hi:
            return f"X/Y speed must be {lo:.3f} to {hi:.3f} mm/s"
        with self._read_lock:
            moving = [a for a in REMOTE_MAX_STEP if self._moving(a)]
        if moving:                                       # setting it holds the window up for a moment: not while the stamp moves
            return f"{' and '.join(moving)} still moving"
        return self._set_xy_speed(value)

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
                spare = 0.04 if ax in self.edges else 0.0      # few levels then; the API takes 5 % beyond them, for a speed box near one
                lo, hi = max(lo, r["min"] * (1 - spare)), min(hi, r["max"] * (1 + spare))
        if lo < hi:
            self.speed_range = (lo, hi)
            if self.speed_mm is None or not (lo <= self.speed_mm <= hi):
                table = self.levels.get("x") or next(iter(self.levels.values()))
                self.speed_mm = min(hi, max(lo, table[MOVE_SPEED]["speed"] * self.pulse_mm["X"]))

    def _apply_speed(self, ax: str) -> str:
        """Returns what went wrong, or ''."""
        value = self.speed_mm
        try:
            if self.speed_range:
                self._applied[ax] = self.api.speed_mm(ax.lower(), value)
            else:
                self._applied[ax] = self.api.speed(ax.lower(), MOVE_SPEED)
        except StageError as e:
            self._report(f"Speed {ax}", e)
            self._speed_bad.add(ax)
            return f"{ax}: {e}"
        if self.speed_mm != value:             # changed meanwhile, by the window or after a reconnect
            self._resend_speed.add(ax)
        else:
            self._speed_bad.discard(ax)
        return ""

    def _show_speed(self):
        """The real speed of each axis, and the box of the requested one."""
        typing = self.focus_get()
        for ax in ("X", "Y"):
            got = self._applied.get(ax) or {}
            if self.entries[ax, "speed"] is not typing:
                self._set_var(self.speed_var[ax], f"{got['mmPerSec']:.3f}" if got.get("mmPerSec") else "")
        for v, b in list(self.speed_boxes.items()):
            if self.speed_range and not self.speed_range[0] <= v <= self.speed_range[1]:     # Auto Zero did not measure it
                b.pack_forget()
                del self.speed_boxes[v]
                continue
            on = self.speed_mm is not None and abs(self.speed_mm - v) < 1e-6
            if (b.cget("bg") == ui.ACTIVE_BG) != on:
                ui.paint(b, on)

    def _send_xy_speed(self, ax):
        value = self._number(self.speed_var[ax].get())
        self.focus_set()
        if not self.speed_range:
            return self._set_status(f"X/Y speed is fixed (no {SPEED_CAL_FILE}).")
        lo, hi = self.speed_range
        if value is None or not lo <= value <= hi:
            return self._set_status(f"X/Y speed must be {lo:.3f} to {hi:.3f} mm/s.")
        self._set_xy_speed(value)

    def _set_xy_speed(self, value: float) -> str:
        """One speed for both axes; each runs at its closest controller level. Returns what went wrong, or ''."""
        if self._xy_blocked():
            return "the stage is locked or Auto Zero is running"
        self._note("X/Y", "speed", f"X/Y speed {value:g} mm/s", value, "mm/s")
        self._speed_bad.update(ax for ax in ("X", "Y") if self.conn[ax])      # until each has taken it
        self.speed_mm = value
        errors = [e for e in (self._apply_speed(ax) for ax in ("X", "Y") if self.conn[ax]) if e]
        self._show_speed()
        self.log("[SPEED] " + ", ".join(f"{ax} {a['mmPerSec']:.3f} mm/s (level {a['level']})"
                                        for ax, a in sorted(self._applied.items()) if a and a.get("mmPerSec")))
        save_config_value(CONFIG_PATH, "Motion", "speed_mm_s", f"{self.speed_mm:.4f}")
        return "; ".join(errors)

    # ---- Auto Zero (XY only) ----
    def _set_status(self, text: str):
        self._status_msg = text

    def _edges_date(self, ax) -> str:
        return self.edges[ax]["entry"]["date"] if ax in self.edges else ""

    def _unmeasured(self) -> str:
        bad = [ax for ax in ("X", "Y") if self.conn[ax] and ax not in self.edges]
        return f"The edges of {' and '.join(bad)} are not measured" if bad else ""

    def _edge_half(self, ax, extra=0.0) -> int:
        """The + limit in counts: the real end minus the margin. extra: the part of the counts made after the end was reached."""
        return round((STROKE_MM / 2 * (1 - extra) - self.cfg["limit_margin_mm"]) / self.pulse_mm[ax])

    def _edge_levels(self, ax) -> list:
        """The levels Auto Zero measures: those nearest to the fast Speed boxes."""
        table = self.levels[ax.lower()]
        return sorted({min(table, key=lambda l: abs(table[l]["speed"] * self.pulse_mm[ax] - v))
                       for v in SPEED_BOXES if v >= EDGE_MIN_MM_S} - {MOVE_SPEED}, reverse=True)

    def auto_zero(self):
        """Origin return, then the stroke ends, then 0 at the middle; limits = ends - margin. X and Y together, forth and back at
        each fast speed, which gives the distance per count. Without the bench table only at level 24, one axis after the other."""
        if self._xy_blocked():
            return
        if self._goto_thread and self._goto_thread.is_alive():
            messagebox.showwarning("Auto Zero", "The stage is still moving. Wait or press Stop first.")
            return
        axes = [ax for ax in ("X", "Y") if self.conn[ax]]
        if not axes:
            return
        edges = bool(self.levels)
        what = ("X and Y will drive from end to end of their travel and back, both at the same time, at each fast speed. Then they go "
                "to the middle, once, and set 0 there. About 3 minutes. No restart is needed afterwards." if edges else
                "Each XY axis will drive to its origin end, then to its + stroke end, then back "
                "to the middle, and set 0 there. About 2 minutes per axis.")
        if not messagebox.askyesno("Auto Zero (X/Y)", what + " Z and R do not move.\n\n"
                                   "Make sure nothing on the XY stage can collide. Press Stop at any time to abort. "
                                   "Continue?"):
            return
        self._note("/".join(axes), "auto zero", "Auto Zero " + "/".join(axes))
        self.log("[AUTO ZERO] start " + "/".join(axes))
        self._goto_stop.set()
        self._goto_stop = threading.Event()
        self._zero_step = "starting"
        self._zero = {"state": "running", "since": time.monotonic()}
        self._auto_zeroing.set()
        self._goto_thread = threading.Thread(target=self._auto_zero_worker, args=(axes, self._goto_stop, edges), daemon=True)
        self._goto_thread.start()

    def _zero_run(self, ax: str, **how) -> dict:
        # The counter restarts on the way: a position saved before must not be
        # found again if the program dies meanwhile.
        with self._xy_lock:
            self._xy_zeroing.add(ax)
        self._forget_xy(ax)
        try:
            return self.api.auto_zero(ax.lower(), margin=round(self.cfg["limit_margin_mm"] / self.pulse_mm[ax]), **how)
        finally:
            with self._xy_lock:
                self._xy_zeroing.discard(ax)

    def _take_limits(self, ax: str, lo: int, hi: int):
        self.cfg[f"limits_{ax.lower()}"] = [lo, hi]
        self._range_dirty = True
        save_config_value(CONFIG_PATH, "Motion", f"limits_{ax.lower()}", f"{lo},{hi}")

    def _auto_zero_axis(self, ax: str) -> str:
        key = f"minus_end_pulses_{ax.lower()}"
        result = self._zero_run(ax, minus_end_pulses=self.cfg.get(key), level=AUTO_ZERO_SPEED)
        if self.cfg.get(key) is None:
            self.cfg[key] = result["minus"]
            save_config_value(CONFIG_PATH, "Motion", key, str(result["minus"]))
        self._take_limits(ax, *result["limits"])
        return f"{ax} span {result['span']:,d}"

    def _measure_axes(self, axes, stop_event) -> dict:
        """{axis: its counts at each fast level, both ways}, with 0 set in the middle. All axes at the same time, each has its own
        controller. If one fails, the others stop too."""
        got, errors = {}, []

        def measure(ax):
            try:
                if stop_event.is_set() or errors:
                    raise StageError("stopped")
                counts = self._zero_run(ax, levels=self._edge_levels(ax))
                if "forth" not in counts:
                    raise StageError("the link program is older than this window and must be updated")
                got[ax] = counts
            except Exception as e:
                errors.append(e if isinstance(e, StageError) else StageError(repr(e)))
                for other in () if stop_event.is_set() else axes:      # a Stop has reached them all
                    if other != ax and other not in got:
                        try:
                            self.api.stop(other.lower())
                        except StageError as e2:
                            self.log(f"[ERR] Stop {other}: {e2}")
        threads = [threading.Thread(target=measure, args=(ax,), daemon=True) for ax in axes]
        for t in threads:
            t.start()
        for t in threads:
            t.join()
        if errors:
            raise errors[0]
        return got

    def _use_edges(self, measured: dict):
        """Limits and scale from the counts: into use at once, and saved -> (what to tell the person, does an old scale stay).
        An axis whose counts cannot be right keeps the scale it has."""
        kept = []
        for ax, got in measured.items():
            forth, back, extra = got["forth"], got["back"], max(0.0, got["extra"] / got["span"])
            self.log(f"[EDGES] {ax} counts over {STROKE_MM:g} mm, forth / back: "
                     + ", ".join(f"level {l}: {n:,d} / {back.get(l, 0):,d} ({back.get(l, 0) / n - 1:+.1%})" for l, n in forth.items() if n)
                     + f". Counted on at an end: {extra * STROKE_MM:.3f} mm")
            levels = None
            try:
                levels = edge_table(forth, back, self.bench[ax.lower()], self.pulse_mm[ax])
            except ValueError as e:
                kept.append(f"{ax} keeps its old scale: {e}.")
            half = self._edge_half(ax, extra)
            if not levels:                         # the 17.5 mm are in doubt: not beyond the ends it has reached
                reached = got["span"] / 2 * (1 - extra) * self.levels[ax.lower()][got["level"]]["scale"]
                half = min(half, round(reached - self.cfg["limit_margin_mm"] / self.pulse_mm[ax]))
            self.api.configure(ax.lower(), [-half, half], levels)
            self._take_limits(ax, -half, half)
            if levels:
                self.levels = {**self.levels, ax.lower(): levels}
                self.edges = {**self.edges, ax: {"levels": levels, "entry": {
                    "date": time.strftime("%Y-%m-%d %H:%M:%S"), "forth": forth, "back": back, "extra": got["extra"]}}}
        self._init_speed_range()
        try:
            save_xy_position(XY_EDGES_PATH, {ax: e["entry"] for ax, e in self.edges.items()})
        except OSError as e:
            kept.append(f"The new scale is in use, but could not be saved ({e}): run Auto Zero again after a restart.")
        return " ".join(["Auto zero done: 0 is the middle.", *kept]), bool(kept)

    def _auto_zero_worker(self, axes, stop_event, edges=False):
        done, end, result = [], "stopped", None
        try:
            for ax in () if edges else axes:
                if stop_event.is_set():
                    raise StageError("stopped")
                done.append(self._auto_zero_axis(ax))
            if edges:                          # used only after all of it: a Stop before leaves the old scale
                result = self._use_edges(self._measure_axes(axes, stop_event))
                self._set_status(result[0])
                self.log(f"[AUTO ZERO] {result[0]}")
            else:
                self._set_status(f"Auto zero done: 0 is the middle ({'; '.join(done)} pulses).")
                self.log(f"[AUTO ZERO] done ({'; '.join(done)})")
            end = "done"
        except StageError as e:
            for ax in axes if edges else axes[len(done):len(done) + 1]:
                self.cfg[f"limits_{ax.lower()}"] = None
                self._range_dirty = True
                save_config_value(CONFIG_PATH, "Motion", f"limits_{ax.lower()}", "")
            ok = f" ({', '.join(d.split()[0] for d in done)} already zeroed)" if done else ""
            self._set_status(f"Auto zero stopped: {e}. Position not confirmed{ok}; run Auto Zero again.")
            self.log(f"[AUTO ZERO] stopped: {e}")
        finally:
            try:
                for ax in axes:
                    self._apply_speed(ax)
            finally:
                self._zero = {"state": end, "text": " and ".join(axes), "at": time.strftime("%H:%M"), "since": time.monotonic(),
                              "kept": bool(result and result[1])}
                self._auto_zeroing.clear()

    def _zero_state(self) -> str:
        """Auto Zero: "running", "done" or "stopped" since the start; else "needed", "ok" (not needed) or "off" (no X/Y)."""
        zero, unknown = self._zero, [ax for ax in ("X", "Y") if self.conn[ax] and not self._xy_known[ax]]
        if zero["state"] == "done" and unknown and time.monotonic() - zero["since"] >= 2:      # the next read confirms it
            return "needed"
        return zero["state"] or ("needed" if unknown else "ok" if self.conn["X"] or self.conn["Y"] else "off")

    def _show_zero(self):
        """The strip under Global, and the button."""
        zero, state, panel = self._zero, self._zero_state(), T["panel"]
        if state == "running":
            m, s = divmod(int(time.monotonic() - zero["since"]), 60)
            look = f"AUTO ZERO IS RUNNING  ({m}:{s:02d})   {self._zero_step}   Keep the stage clear", ui.BUSY_BG, ui.UI_FG
        elif state == "done" and zero["kept"]:
            look = f"AUTO ZERO FINISHED at {zero['at']}, BUT WITH AN OLD SCALE   See the text at the bottom", T["accent2"], "white"
        elif state == "done":
            look = f"AUTO ZERO FINISHED at {zero['at']}   0 is in the middle of {zero['text']}", T["accent3"], "white"
        elif state == "stopped":
            look = f"AUTO ZERO STOPPED at {zero['at']}, NOT FINISHED   Run it again when the stage is clear", T["accent2"], "white"
        elif state == "needed":
            unknown = " and ".join(ax for ax in ("X", "Y") if self.conn[ax] and not self._xy_known[ax])
            look = f"Auto Zero needed: the position of {unknown} is not confirmed", panel, T["accent2"]
        elif state == "ok":
            look = "Auto Zero not needed: the X/Y position is confirmed" + (f"   {self._unmeasured()}" if self._unmeasured() else ""), panel, T["text_dim"]
        else:
            look = "X/Y not connected", panel, T["text_dim"]
        ui.show(self.zero_strip, text=look[0], bg=look[1], fg=look[2])
        busy = state == "running"
        ui.show(self.autozero_btn, text="Zeroing..." if busy else "Auto Zero", bg=ui.BUSY_BG if busy else ui.UI_BG)

    def _stop_all_button(self):
        self._remote_off()
        self._note("", "stop", "Stop All (button)")
        self.stop_all()

    def stop_all(self) -> str:
        """Big Stop: every axis, X Y Z R; also aborts Auto Zero. Returns what went wrong, or ''."""
        self._count_stop()
        self._goto_stop.set()
        self._zr_steps.clear()
        error = self._send_stop()
        self.log("[STOP] all axes")
        return error

    def _send_stop(self) -> str:
        if self.api and any(self.conn.values()):
            try:
                self.api.stop()
                if any(self.conn[ax] and not self._read_ok[ax] for ax in ZR_AXES):   # the API passes over it
                    return "the Z/R controller does not answer, it may still move"
            except StageError as e:
                self._report("Stop", e)
                return str(e)
        return ""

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
            self._zr_gui_move[ax] = tag != "STEP"   # keys wait for it, but not for their own steps
            self.log(f"[{tag}] {ax} -> {clamped:.4f} {ZR_UNIT[ax]}")
        except StageError as e:
            self._zr_steps.pop(ax, None)
            self._report(f"{tag} {ax}", e)

    def _zr_rel(self, ax, sgn: int):
        if not self._zr_ok(ax):
            return
        step = self._number(self.rel_var[ax].get())
        if not step or step < 0:
            return self._set_status(f"{ax}: Relative must be a number above 0.")
        self._note(ax, "step", f"{ax} step {step * sgn:+g} {ZR_UNIT[ax]}", step * sgn, ZR_UNIT[ax])
        self._zr_step(ax, step * sgn, "REL")

    def _zr_step(self, ax, step: float, tag: str):
        """The first step goes at once. Quick ones after it are added up: the MCC-4
        stopped answering after many moves in a short time."""
        self._zr_steps[ax] = self._zr_steps.get(ax, 0.0) + step
        if ax not in self._zr_wait:
            self._zr_send_steps(ax, tag)

    def _zr_send_steps(self, ax, tag):
        self._zr_wait.discard(ax)
        step = self._zr_steps.pop(ax, 0.0)
        if step and self._zr_ok(ax) and any(self.conn[a] and not self._read_ok[a] for a in ZR_AXES):   # one controller, one doubt
            self._set_status(f"{ax}: no step, it would start from the last reading. Wait until the ? is gone.")
        elif step and self._zr_ok(ax):
            self._zr_wait.add(ax)
            self._zr_move_to(ax, self._zr_pos(ax) + step, tag)
            self.after(STEP_GAP_MS, self._zr_send_steps, ax, tag)

    def _zr_home(self, ax):
        if self._zr_ok(ax) and messagebox.askyesno("Confirm move", f"Move {ax} to 0 {ZR_UNIT[ax]}?") and self._zr_ok(ax):
            self._note(ax, "go to", f"{ax} go to 0 {ZR_UNIT[ax]} (button)", 0.0, ZR_UNIT[ax])
            self._zr_move_to(ax, 0.0, "HOME")

    def _zr_hold(self, ax, direction: int):
        """Move toward the limit at the axis' speed until the button is released."""
        if not self._zr_ok(ax):
            return
        speed = (self._motion.get(ax) or {}).get("speed") or 0.0
        self._note(ax, "hold", f"{ax} hold {'+' if direction > 0 else '-'} at {speed:.3f} {ZR_UNIT[ax]}/s",
                   direction * speed, f"{ZR_UNIT[ax]}/s")
        try:
            self.api.hold(ax.lower(), direction, HOLD_PULSES)
            self.log(f"[JOG] {ax} {'+' if direction > 0 else '-'}")
        except StageError as e:
            self._report(f"Jog {ax}", e)

    def _zr_release(self, ax):
        self._count_stop(release=True)
        self._note(ax, "release", f"{ax} released (stops)")
        self._zr_stop(ax)

    def _zr_stop_button(self, ax):
        self._count_stop()
        self._remote_off()
        self._note(ax, "stop", f"Stop {ax} (button)")
        self._zr_stop(ax)

    def _zr_stop(self, ax):
        self._zr_steps.pop(ax, None)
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
        speed = self._number(self.speed_var[ax].get()) if speed is None else speed
        accel = self._number(self.accel_var[ax].get()) if accel is None else accel
        self.focus_set()
        if not (speed and accel and speed > 0 and accel > 0):
            return self._set_status(f"{ax}: speed and acc must be numbers above 0.")
        old = self._motion.get(ax) or {}
        # The fields show 3 decimals: one that was not edited is not a change.
        speed, accel = (old[k] if k in old and f"{old[k]:.3f}" == f"{v:.3f}" else v
                        for k, v in (("speed", speed), ("accel", accel)))
        if abs(speed - old.get("speed", -1)) < 1e-6 and abs(accel - old.get("accel", -1)) < 1e-6:
            return
        u = ZR_UNIT[ax]
        if confirm and not messagebox.askyesno(
                "Confirm", f"Axis {ax}\n\nSpeed {old.get('speed', float('nan')):.3f} \u2192 {speed:.3f} {u}/s\n"
                           f"Accel {old.get('accel', float('nan')):.3f} \u2192 {accel:.3f} {u}/s\u00b2"):
            self._fill_motion(ax, force=True)
            return
        self._note(ax, "speed", f"{ax} speed {speed:g} {u}/s, acc {accel:g} {u}/s\u00b2", speed, f"{u}/s")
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
        m, typing = self._motion.get(ax) or {}, self.focus_get()
        for key, var in (("speed", self.speed_var[ax]), ("accel", self.accel_var[ax])):
            if key in m and (force or self.entries[ax, key] is not typing):
                self._set_var(var, f"{m[key]:.3f}")

    # ---- keyboard (global, as MotionControl.py) ----
    def _start_extras(self):
        if keyboard is not None and self.cfg["keyboard"]:
            self._keys = queue.Queue()
            self._held = {}
            try:
                keyboard.hook(lambda ev: self._keys.put((time.monotonic(), ev.event_type, ev.name, keyboard.is_pressed("shift"),
                                                         keyboard.is_pressed("ctrl"), keyboard.is_pressed("alt"))))
                self.after(20, self._drain_keys)
            except Exception as e:
                self.log(f"[KEYS] keyboard hook failed: {e}")
        if self.cfg["api_enabled"]:
            self._drain_remote()
            threading.Thread(target=self._run_status_api, daemon=True).start()
        settings = load_mqtt_settings(CONFIG_PATH, self.cfg["mqtt_config"])
        if settings and mqtt is not None and settings["host"]:
            try:
                self.mqtt = MqttPublisher(settings, self.log)
            except Exception as e:
                self.log(f"[MQTT] {e}")

    def _run_status_api(self):
        gui = self

        class Handler(BaseHTTPRequestHandler):
            timeout = 10

            def do_GET(self):
                url = urlsplit(self.path)
                if url.path == "/api/status":
                    data = gui.api_state
                elif url.path not in ("/api/inputs", "/api/v1/status"):
                    return self.send_error(404)
                elif self.client_address[0] != "127.0.0.1":
                    return self.send_error(403)
                elif url.path == "/api/v1/status":
                    data = gui._remote_status()
                else:
                    args = dict(parse_qsl(url.query))
                    after = args.get("after", "")
                    data = gui._inputs_since(args.get("run", ""), int(after) if after.isdecimal() else 0)
                self._answer(200, data)

            def do_POST(self):
                try:                           # read it also for a refusal: Windows drops the answer if something is left unread
                    size = int(self.headers.get("Content-Length") or 0)
                    text = self.rfile.read(size) if 0 <= size <= 4096 else None
                except ValueError:
                    text = None
                # The header keeps web pages out: a browser may not send it to another site unasked.
                if self.client_address[0] != "127.0.0.1" or self.headers.get("X-Universal-Control") != "1" or self.headers.get("Origin"):
                    return self.send_error(403)
                prefix = "/api/v1/command/"
                if not self.path.startswith(prefix):
                    return self.send_error(404)
                try:
                    if text is None:
                        raise ValueError
                    asked = json.loads(text or b"{}")
                    if not isinstance(asked, dict):
                        raise ValueError
                except ValueError:
                    return self._answer(400, dict(ok=False, accepted=False, error="the body must be a small JSON object"))
                self._answer(*gui._remote_command(self.path[len(prefix):], asked))

            def _answer(self, code, data):
                body = json.dumps(data).encode()
                self.send_response(code)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def log_message(self, *args):
                pass

        class Server(ThreadingHTTPServer):
            allow_reuse_address = False   # on Windows two programs could share the port

            def handle_error(self, *args):   # the reader left
                pass

        server = told = None
        while server is None and not self._closing.is_set():
            try:
                server = Server(("0.0.0.0", self.cfg["api_port"]), Handler)
            except OSError as e:
                if not told:
                    told = f"port {self.cfg['api_port']} is taken by another program ({e})"
                    self.log(f"[API] {told}: other programs cannot reach this window. Trying again until it is free")
                self._closing.wait(PORT_RETRY_S)
        if server:
            if told:
                self.log(f"[API] port {self.cfg['api_port']} is free now: other programs can reach this window")
            server.serve_forever()

    def _drain_keys(self):
        try:
            while True:
                t, kind, *key = self._keys.get_nowait()
                if kind == "up" or time.monotonic() - t < KEY_LATE_S:
                    self._on_key(kind, *key)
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
        if abs(self._zr_clamp("Z", self._zr_pos("Z") + step) - self._zr_pos("Z")) < 1e-7:
            return
        self._note("Z", "step", f"Z step {step:+g} mm (keyboard)", step, "mm")
        self._zr_step("Z", step, "STEP")

    def _key_jog_start(self, direction, speed, accel):
        """Hold-to-move at a jog speed; the axis' own speed is restored on release."""
        self._note("Z", "hold", f"Z hold {'+' if direction > 0 else '-'} at {speed:.3f} mm/s (keyboard)",
                   direction * speed, "mm/s")
        self._key_jog = True   # before the calls: letting go must send Stop even if one gets no answer
        self._zr_steps.pop("Z", None)
        self._jog_speed = speed
        try:
            self._jog_restore = dict(self._motion.get("Z") or {})
            self.api.set_motion("z", speed, accel)
            self.api.hold("z", direction, HOLD_PULSES)
            self.log(f"[VEL] Jog Z {'+' if direction > 0 else '-'} at {speed} mm/s")
        except StageError as e:
            self._report("Jog Z", e)

    def _key_jog_stop(self):
        if not self._key_jog:
            return
        self._key_jog = False
        self._count_stop(release=True)
        self._note("Z", "release", "Z released (keyboard, stops)")
        self._zr_stop("Z")
        r = self._jog_restore
        if r.get("speed") and r.get("accel"):
            try:
                self.api.set_motion("z", r["speed"], r["accel"])
            except StageError as e:
                self._report("Restore Z speed", e)

    # ------------------------------------------------------------------
    # Polling and display
    # ------------------------------------------------------------------
    def _believe(self, ax, new: float, other) -> bool:
        """Is this reading of Z or R the position? Not if it is further off than the axis can go in that time, plus one
        remote step: a wrong answer, or its counter was reset, which JUMP_READS equal readings tell apart.
        other: what the other of the two reads now, or None. The controller has answered for R with the place of Z
        (25 Dec 2026), so that has to last ZR_LOST_S before it counts, and is noticed also when the two are close."""
        old, moving, pulse = self._zr_pos(ax), self._moving(ax), 1.01 / ZR_PULSES_PER_UNIT
        speed = max((self._motion.get(ax) or {}).get("speed") or self.cfg["zr"][ax]["speed"], max(self._jog_speed, self._go_speed) if ax == "Z" else 0)
        reach = REMOTE_MAX_STEP[ax] + 2 * speed * (time.monotonic() - self._read_t[ax] if moving else 0)
        swapped = abs(new - old) > pulse and not moving and any(
            place is not None and abs(new - place) <= pulse for place in (other, self._zr_pos("R" if ax == "Z" else "Z")))
        if not self._read_t[ax] or abs(new - old) <= reach and not swapped:
            if self._doubt.pop(ax, None):
                self.log(f"[POSITION] {ax} reads {new:+.4f} again: the wrong answer was thrown away")
            return True
        last, reads, since = self._doubt.get(ax, (new, 0, time.monotonic()))
        if not reads:
            self.log(f"[POSITION] {ax} reads {new:+.4f} instead of {old:+.4f} {ZR_UNIT[ax]}: not believed yet, reading again")
        if abs(new - last) > reach:            # wrong in another way: count again
            reads, since = 0, time.monotonic()
        self._doubt[ax] = new, reads + 1, since
        if reads + 1 < JUMP_READS or swapped and time.monotonic() - since < ZR_LOST_S:
            return False
        del self._doubt[ax]
        self._jumped(ax, old, new)
        return True

    def _jumped(self, ax, old: float, new: float):
        was_on = self._remote_on["Z/R"]
        self._zr_restarted()
        if was_on:                     # a remote step under way has a target from the old zero
            for a in ZR_AXES:
                self._zr_stop(a)
        self._set_status(f"{ax}: the readout jumped. Check the position before moving.")
        self.log(f"[POSITION] {ax} jumped from {old:+.4f} to {new:+.4f} {ZR_UNIT[ax]}: controller restarted?")

    def _publish_read(self, t, good):
        """good: the axes that could be read, asked for at t. All others count as not readable."""
        with self._read_lock:
            self._read_done = time.monotonic()
            if good:
                self._read_at = round(time.time() - (time.monotonic() - t), 3)
            for ax in self._read_ok:
                self._read_ok[ax] = ax in good
                if ax in good:
                    self._pos_pulse[ax], self._busy[ax] = good[ax]["position"], bool(good[ax].get("busy"))
                    self._read_t[ax] = t

    def _poll_positions(self):
        zr_error = mistake = ""                        # why Z or R could not be read; X and Y tell it by an event
        failures, mute, old_api = 0, 0, False
        while not self._closing.is_set():
            while self._resend_speed:
                self._apply_speed(self._resend_speed.pop())
            if self.api and (any(self.conn.values()) or self._wanted):
                t, gen, good = time.monotonic(), self._stop_gen, {}
                try:
                    answer = self.api.positions()
                    good = {name.upper(): st for name, st in answer.items() if "position" in st}
                    errors = [st["error"] for name, st in answer.items() if name in ("z", "r") and "position" not in st and st.get("error")]
                    if errors and errors[0] != zr_error and "not running" not in errors[0]:      # that one only follows from another
                        self.log(f"[API] Z/R cannot be read: {errors[0]}")
                    zr_error = errors[0] if errors else ""
                    if not old_api and any("speed" in good.get(ax, {}) for ax in ZR_AXES):   # gone since fix/mcc4-hang
                        old_api = True
                        self.log("[API] onway-3-axis-long-range is too old: a Z/R controller that hangs will not come "
                                 "back, and Stop will not reach it. Use its branch fix/mcc4-hang (INSTALL.md).")
                    zr = {ax: good[ax]["position"] / ZR_PULSES_PER_UNIT for ax in ZR_AXES if ax in good}
                    for ax, new in zr.items():
                        if not self._believe(ax, new, zr.get("R" if ax == "Z" else "Z")):
                            del good[ax]               # counts as not readable: shown with "?", and nobody steps
                    self._watch_link(t, gen, good)
                    self._publish_read(t, good)
                    for ax, st in good.items():
                        if ax in ("X", "Y"):
                            self._track_xy(ax, st)
                            at_end = bool(st.get("strokeEnd")) and not self._xy_known[ax]
                            if at_end and not self._xy_at_end[ax] and not self._auto_zeroing.is_set():
                                self._set_status(f"{ax}: end of travel reached, stopped by the controller.")
                                self.log(f"[POSITION] {ax} reached the end of its travel")
                            self._xy_at_end[ax] = at_end
                        elif not st.get("busy"):
                            self._zr_gui_move[ax] = False
                    failures = mute = 0
                    self._contact = True
                except Exception as e:                 # whatever it is, this thread must go on: else the last position stands for ever
                    good = {}
                    if not isinstance(e, StageError) and mistake != repr(e):
                        mistake = repr(e)
                        self.log(f"[ERR] Reading the positions: {mistake}")
                    self._watch_link(t, gen, good)
                    self._publish_read(t, good)
                    failures += 1
                    mute = mute + 1 if str(e).startswith("No reply") else 0
                    if failures == 20:
                        self._contact = False
                        self._set_status("Lost contact with the controllers. Trying again.")
                try:
                    self._watch_api(good, mute)
                except Exception as e:                 # this thread must go on
                    self.log(f"[ERR] Starting the link program again: {e!r}")
            self._closing.wait(POLL_INTERVAL_S)

    def _publish_state(self, x_mm, y_mm):
        """For /api/status and MQTT, X and Y with the motor's own sign. None = not connected or not readable now."""
        here = {"X": x_mm, "Y": y_mm, "Z": self._zr_pos("Z"), "R": self._zr_pos("R")}
        state = {f"{ax.lower()}_position": None if self._shown(ax) is None else round(mm, 4) for ax, mm in here.items()}
        for ax in ZR_AXES:
            m = (self._motion.get(ax) or {}) if self.conn[ax] else {}
            for name, key in (("velocity", "speed"), ("acceleration", "accel")):
                state[f"{ax.lower()}_{name}"] = round(m[key], 4) if key in m else None
        self.api_state = state
        now = time.monotonic()
        # Compared with what was sent, not with the last look: the end of a move must not be left out.
        if self.mqtt and now - self._mqtt_t >= (MQTT_GAP_S if state != self._mqtt_sent else MQTT_REPEAT_S):
            self._mqtt_t, self._mqtt_sent = now, state
            self.mqtt.publish(state)

    @staticmethod
    def _set_var(var, text):
        if var.get() != text:
            var.set(text)

    def update_positions(self):
        try:
            if self.remote["Z/R"].get() and not self._remote_on["Z/R"]:      # _zr_restarted switched it off
                self.remote["Z/R"].set(False)
                self._on_remote("Z/R")
            x_motor = self._pos_pulse["X"] * self.pulse_mm["X"] if self.conn["X"] else 0.0
            y_motor = self._pos_pulse["Y"] * self.pulse_mm["Y"] if self.conn["Y"] else 0.0
            x_plot, y_plot = self._sign("X") * x_motor, self._sign("Y") * y_motor
            if self._range_dirty:
                self._range_dirty = False
                self._setup_axes()
            u, (_, fmt) = self._u(), UNITS[self.unit.get()]
            typing = self.focus_get()
            # Only touch widgets whose text changed: redrawing every 100 ms
            # while idle cost about half a CPU core.
            for ax, v in (("X", x_plot), ("Y", y_plot)):
                if self.entries[ax, "pos"] is not typing:
                    known = self._xy_known[ax] and self._read_ok[ax] or not self.conn[ax]
                    self._set_var(self.pos_var[ax], fmt.format(v * u + 0.0) + ("" if known else " ?") if self.conn[ax]
                                  else ("offline" if self.active[ax] else "N/A"))
                    ui.show(self.entries[ax, "pos"], fg=T["text"] if known else T["accent2"])
            for ax in ZR_AXES:
                if self.entries[ax, "pos"] is not typing:
                    read = self._read_ok[ax] or not self.conn[ax]
                    self._set_var(self.pos_var[ax], f"{self._zr_pos(ax):+.4f}" + ("" if read else " ?") if self.conn[ax] else
                                  ("offline" if self.active[ax] else "off"))
                    ui.show(self.entries[ax, "pos"], fg=T["text"] if read else T["accent2"])
                self._fill_motion(ax)
            self._show_speed()
            drawn = self._clamp_plot(x_plot, y_plot)
            if drawn != self._drawn_point:
                self._place_point(drawn)
            z = self._zr_pos("Z") if self.conn["Z"] else None
            if z != self._drawn_z or z is None and not self.height_canvas.find_all():
                self._draw_height(z)
            if self.status_var.get() != self._status_msg:
                self.status_var.set(self._status_msg)
            self._show_zero()
            unknown = any(self.conn[ax] and not self._xy_known[ax] for ax in ("X", "Y"))
            attention = not self._contact or unknown and not self._auto_zeroing.is_set()
            ui.show(self.status_label, fg=T["accent2"] if attention else T["text_dim"])
            ui.show(self.live_label, text="Live" if self._contact else "Offline",
                    fg=T["accent3"] if self._contact else T["accent2"])
            self._publish_state(x_motor, y_motor)
            lines = []
            while not self._log_lines.empty():
                lines.append(self._log_lines.get_nowait())
            if lines:
                ui.add_lines(self.log_box, "\n".join(lines))
        except Exception:
            pass
        self.after(100, self.update_positions)


if __name__ == "__main__":
    place = only_window(WINDOW_LOCK)
    if isinstance(place, str):
        tk.Tk().withdraw()
        messagebox.showinfo("Transfer Pearl stage", place)
        sys.exit()
    PearlStageGUI(place).mainloop()
