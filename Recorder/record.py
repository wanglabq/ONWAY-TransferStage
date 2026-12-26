"""
Records the Pearl camera at a low rate, with every input made in the stage and
temperature windows. Only reads from the other programs: nothing here can move
the stage, change the temperature or change the camera.

  camera       Pearl Camera window (universal-control, --share), port 8766
  stage        PearlStage.py, /api/inputs on its status port
  temperature  TempControl_MQTT_LongHistory.py, GET /api/data

The temperature program has no list of inputs, so its inputs are found as
changes of the setpoint, of the controller parameters and of its settings file.
"""
import configparser
import csv
import io
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.request
from collections import deque
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
CAMERA_URL = "http://127.0.0.1:8766"
FULL_SIZE = 8192                 # the camera program never enlarges a picture
MIN_FREE = 500e6                 # below this only inputs and readings are kept
STEADY_S = 5                     # a reading at least this often, more when something changes
VALUES = ("x_mm", "y_mm", "z_mm", "r_deg", "temperature_c", "setpoint_c", "power_pct")
PARAMETERS = ("P", "I", "D", "Cycle", "Correction", "Filter", "OvertempAlarm")
# Settings of the temperature window's Configuration dialog. Nothing else is read.
TEMP_SETTINGS = (("Serial", "port", "COM port"), ("General", "api_port", "API port"),
                 ("General", "api_enabled", "API"), ("General", "save_logs", "Save logs"),
                 ("Logging", "directory", "Log folder"))

_open = urllib.request.build_opener(urllib.request.ProxyHandler({})).open


def fetch(url, headers=None, timeout=4):
    with _open(urllib.request.Request(url, headers=headers or {}), timeout=timeout) as reply:
        return reply.read(), reply.headers


def fetch_json(url, headers=None):
    return json.loads(fetch(url, headers)[0])


def stamp(t):
    return datetime.fromtimestamp(t).isoformat(sep=" ", timespec="milliseconds")


def read_ini(path):
    cfg = configparser.ConfigParser(interpolation=None)
    try:
        cfg.read(path, encoding="utf-8")
    except (OSError, configparser.Error, UnicodeError):
        pass
    return cfg


def upload(folder):
    """Starts the upload to Box (box.py) as a program of its own, which goes on when this one is closed.
    It does nothing if nobody has signed in. Only for the folder of the recorder's settings, never for another one."""
    ours = read_ini(os.path.join(HERE, "recorder.ini")).get("Recorder", "folder", fallback="")
    if ours and os.path.normcase(os.path.normpath(ours)) == os.path.normcase(os.path.normpath(folder)):
        try:
            subprocess.Popen([sys.executable, os.path.join(HERE, "box.py")], cwd=HERE, close_fds=True, stdin=subprocess.DEVNULL,
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=0x08000000 | 0x00004000)
        except OSError:
            pass                                 # the recording is saved; the next one uploads this one too


class Table:
    """CSV file. Rows wait in memory while the file cannot be written, e.g. while
    the network drive is away."""

    def __init__(self, path, header):
        self.path, self.rows = path, 0
        self._waiting, self._lock, self._write = [], threading.Lock(), threading.Lock()
        self._add(header, "\ufeff")          # so Excel reads the degree and micro signs

    def _add(self, row, start=""):
        out = io.StringIO()
        csv.writer(out).writerow(row)
        with self._lock:
            self._waiting.append(start + out.getvalue())

    def add(self, row):
        self._add(["" if v is None else v for v in row])
        self.rows += 1

    def flush(self, path=None):
        with self._write:
            with self._lock:
                rows, self._waiting = self._waiting, []
            if not rows:
                return
            try:
                with open(path or self.path, "ab") as f:
                    f.write("".join(rows).encode("utf-8"))
            except OSError:
                with self._lock:
                    self._waiting = rows + self._waiting
                raise

    def close(self):
        """Last write. If the file is still blocked, the rest goes in a file next to it."""
        try:
            self.flush()
        except OSError:
            base, ext = os.path.splitext(self.path)
            self.flush(f"{base} (rest){ext}")


class Recording:
    """One folder: pictures, pictures.csv, inputs.csv, readings.csv, info.json."""

    def __init__(self, base, name, every, size, sources):
        self.started = time.time()
        self.stopped = None
        self.every, self.size, self.sources = every, size, sources
        name = re.sub(r'[<>:"/\\|?*\x00-\x1f\s]+', " ", name).strip(" .")[:80]
        first = datetime.fromtimestamp(self.started).strftime("%Y-%m-%d_%H-%M-%S") + (f" {name}" if name else "")
        os.makedirs(base, exist_ok=True)
        for n in range(1, 100):
            self.folder = os.path.join(base, first + (f" ({n})" if n > 1 else ""))
            try:
                os.mkdir(self.folder)
                break
            except FileExistsError:
                continue
        os.mkdir(os.path.join(self.folder, "pictures"))
        self.pictures = Table(os.path.join(self.folder, "pictures.csv"),
                              ("picture", "time", "elapsed_s", "file", "exposure_ms", "gain", "width", "height") + VALUES)
        self.inputs = Table(os.path.join(self.folder, "inputs.csv"),
                            ("time", "elapsed_s", "program", "kind", "axis", "action", "value", "unit", "text") + VALUES)
        self.readings = Table(os.path.join(self.folder, "readings.csv"), ("time", "elapsed_s") + VALUES)
        self.tables = (self.pictures, self.inputs, self.readings)
        self.bytes, self.missed, self.input_count = 0, 0, 0
        self.lines = deque(maxlen=500)       # for the window
        self.line_count = 0
        self.problem = ""
        self.full = False                    # the disk is nearly full
        self._row, self._row_t, self._lock = None, 0.0, threading.Lock()
        self.save_info()
        for table in self.tables:            # a folder that cannot be written fails here, not later
            table.flush()

    def elapsed(self, t=None):
        return round((t or self.stopped or time.time()) - self.started, 3)

    def values(self):
        state = {}
        for source in self.sources:
            state.update(source.values)
        return tuple(state.get(k) for k in VALUES)

    def note(self, program, text, kind="message", axis="", action="", value=None, unit="", t=None):
        t = t or time.time()
        if t < self.started or self.stopped and t > self.stopped:
            return
        self.inputs.add((stamp(t), self.elapsed(t), program, kind, axis, action, value, unit, text) + self.values())
        with self._lock:
            self.input_count += kind == "input"
            self.line_count += 1
            self.lines.append(f"{datetime.fromtimestamp(t):%H:%M:%S}  {program}: {text}")

    def picture(self, data, meta):
        number = self.pictures.rows + 1
        t = datetime.fromisoformat(meta["received_at"]).timestamp()
        file = f"{number:06d}_{datetime.fromtimestamp(t):%H-%M-%S}.{int(t % 1 * 1000):03d}.jpg"
        path = os.path.join(self.folder, "pictures", file)
        try:
            with open(path, "wb") as f:
                f.write(data)
        except OSError:
            try:
                os.remove(path)              # half a picture is worse than none
            except OSError:
                pass
            raise
        tags, view = meta.get("tags", {}), meta.get("picture", {})
        self.pictures.add((number, stamp(t), self.elapsed(t), f"pictures/{file}", tags.get("Exposure-ms"),
                           tags.get("Gain"), view.get("width"), view.get("height")) + self.values())
        self.bytes += len(data)

    def reading(self):
        now, row = time.time(), self.values()
        if any(v is not None for v in row) and (row != self._row or now - self._row_t >= STEADY_S):
            self._row, self._row_t = row, now
            self.readings.add((stamp(now), self.elapsed(now)) + row)

    def flush(self):
        for table in self.tables:
            table.flush()

    def save_names(self, names, line):
        """In a file of its own and as a line of inputs.csv. A file that cannot be written never ends a recording."""
        self.note("Recorder", line)
        try:
            with open(os.path.join(self.folder, "names.json"), "w", encoding="utf-8") as f:
                json.dump(names, f, indent=2, ensure_ascii=False)
        except OSError as e:
            self.note("Recorder", f"names.json could not be written: {e.strerror or e}")

    def save_info(self):
        info = dict(program="Transfer Pearl Recorder", started=stamp(self.started),
                    stopped=stamp(self.stopped) if self.stopped else None,
                    seconds=self.elapsed() if self.stopped else None, picture_every_s=self.every,
                    picture_size="full" if self.size >= FULL_SIZE else f"{self.size} px",
                    pictures=self.pictures.rows, pictures_missed=self.missed, inputs=self.input_count,
                    readings=self.readings.rows, sources={s.name: s.text for s in self.sources})
        with open(os.path.join(self.folder, "info.json"), "w", encoding="utf-8") as f:
            json.dump(info, f, indent=2, ensure_ascii=False)


class Source(threading.Thread):
    """Asks one program again and again. ok: True = all there, None = partly, False = not there."""
    busy_s, idle_s = 1.0, 2.0

    def __init__(self, recorder):
        super().__init__(daemon=True)
        self.recorder, self.ok, self.text, self.values = recorder, False, "Checking...", {}
        self._said = None
        self._once = threading.Lock()

    def run(self):
        while not self.recorder.closing.is_set():
            begin = time.monotonic()
            self.check()
            left = -(time.monotonic() - begin)
            if self.recorder.active:
                self.recorder.closing.wait(max(0.05, self.busy_s + left))
            else:                            # Start wakes it at once
                self.recorder.wake.wait(max(0.05, self.idle_s + left))

    def check(self):
        with self._once:
            try:
                self.ok, self.text = self.poll(self.recorder.active)
            except (OSError, ValueError, KeyError, TypeError, AttributeError) as e:
                self.ok, self.text = self.failed(e)
                self.values = {}
            rec = self.recorder.active
            if rec and self._said != (rec, self.ok, self.text):      # any change is part of the record
                self._said = (rec, self.ok, self.text)
                rec.note("Recorder", f"{self.name}: {self.text}")

    def failed(self, error):
        return False, "Not open"


class Stage(Source):
    busy_s, idle_s = 0.25, 1.0

    def __init__(self, recorder, config):
        super().__init__(recorder)
        self.name, self.config, self.run_id, self.last = "Stage", config, "", 0

    def poll(self, rec):
        port = read_ini(self.config).get("Status", "api_port", fallback="5000").strip()
        url = f"http://127.0.0.1:{port}/api"
        try:
            state = fetch_json(f"{url}/inputs?run={self.run_id}&after={self.last}")
        except urllib.error.HTTPError as e:
            if e.code != 404:
                raise
            state = fetch_json(f"{url}/status")
            self.values = dict(x_mm=state["x_position"], y_mm=state["y_position"],
                               z_mm=state["z_position"], r_deg=state["r_position"])
            return None, "Older version: positions only, no inputs"
        p = state["position"]
        self.values = dict(x_mm=p["X"], y_mm=p["Y"], z_mm=p["Z"], r_deg=p["R"])
        if state["run"] != self.run_id:     # the window was opened again
            self.run_id, self.last = state["run"], 0
        for e in state["inputs"]:
            self.last = e["n"]
            if rec:
                rec.note("Stage", e["text"], e["kind"], e["axis"], e["action"], e["value"], e["unit"], e["time"])
        if state["unknown"]:
            return True, f"Ready ({', '.join(state['unknown'])} position not confirmed: Auto Zero needed)"
        return True, "Ready"


class Temperature(Source):
    busy_s, idle_s = 0.5, 2.0

    def __init__(self, recorder, config):
        super().__init__(recorder)
        self.name, self.config, self._old, self._settings = "Temperature", config, {}, None

    def poll(self, rec):
        ini = read_ini(self.config)
        settings = {name: ini.get(section, key, fallback="") for section, key, name in TEMP_SETTINGS}
        for name, value in settings.items():
            if rec and value and self._settings and self._settings[name] not in ("", value):
                rec.note("Temperature", f"{name} {self._settings[name]} -> {value}", "input", "", "setting")
        if any(settings.values()):           # empty while the file is being saved
            self._settings = settings
        data = fetch_json(f"http://127.0.0.1:{settings['API port'].strip() or 5000}/api/data")
        if "SetTemperature" not in data:     # the old MotionControl uses the same port
            return False, "Not connected (another program answers on its port)"
        self.values = dict(temperature_c=data["Temperature"], setpoint_c=data["SetTemperature"],
                           power_pct=data["Power"])
        for key in ("SetTemperature",) + PARAMETERS:
            new, old = data.get(key), self._old.get(key)
            if new is None:
                continue
            if rec and old is not None and new != old:
                if key == "SetTemperature":
                    rec.note("Temperature", f"Setpoint {old:g} -> {new:g} \u00b0C", "input", "", "setpoint", new, "\u00b0C")
                else:
                    rec.note("Temperature", f"{key} {old:g} -> {new:g}", "input", "", "parameter", new)
            self._old[key] = new
        return True, "Ready"

    def failed(self, error):
        self._old = {}
        return False, "Not open, or Connect not pressed yet"


class Camera(Source):
    """Pictures at a fixed rate while recording; only its state otherwise."""

    def __init__(self, recorder):
        super().__init__(recorder)
        self.name, self._due, self._rec = "Camera", 0.0, None

    def run(self):
        while not self.recorder.closing.is_set():
            rec = self.recorder.active
            if rec is None:
                self.check()
                self.recorder.wake.wait(self.idle_s)
                continue
            now = time.monotonic()
            if rec is not self._rec:
                self._rec, self._due = rec, now
            if now < self._due:
                self.recorder.closing.wait(min(0.1, self._due - now))
                continue
            self.check()
            # Keep to the grid. After a slow picture skip the missed times, never catch up.
            late = time.monotonic() - self._due
            self._due += rec.every * (1 + int(max(0.0, late) // rec.every))

    def poll(self, rec):
        headers = {"X-Universal-Control": "1"}
        if rec is None:
            state = fetch_json(f"{CAMERA_URL}/v1/status", headers)
            if not state["live"]:
                return False, "Live view has stopped"
            return True, "Ready"
        if rec.full:
            return False, "Pictures stopped: the disk is nearly full"
        try:
            data, info = fetch(f"{CAMERA_URL}/v1/picture?format=jpeg&fresh=1&max={rec.size}", headers, 15)
        except OSError:
            rec.missed += 1
            raise
        try:
            rec.picture(data, json.loads(info["X-Frame-Metadata"]))
        except OSError as e:
            rec.missed += 1
            rec.problem = f"Cannot save: {e.strerror or e}"
            return False, "Pictures cannot be saved"
        return True, "Ready"

    def failed(self, error):
        if isinstance(error, urllib.error.HTTPError):
            return False, "Live view has stopped"
        return False, "Not open"


class Recorder:
    def __init__(self, stage_config, temp_config):
        self.active = None                   # the Recording in progress
        self.closing, self.wake = threading.Event(), threading.Event()
        self.camera, self.stage = Camera(self), Stage(self, stage_config)
        self.temperature = Temperature(self, temp_config)
        self.sources = (self.camera, self.stage, self.temperature)
        for source in self.sources:
            source.start()
        threading.Thread(target=self._write, daemon=True).start()

    def start(self, base, name="", every=2.0, size=FULL_SIZE):
        rec = Recording(base, name, every, size, self.sources)
        rec.note("Recorder", "Recording started")
        self.active = rec
        self.wake.set()
        return rec

    def stop(self):
        """Ends the recording and saves the rest. Takes up to a few seconds."""
        rec = self.active
        if rec is None:
            return None
        end = time.time()
        for source in (self.stage, self.temperature):    # inputs of the last moment
            source.check()
        rec.note("Recorder", "Recording stopped")
        rec.stopped = max(end, time.time())
        self.active = None
        self.wake.clear()
        with self.camera._once:                          # a picture on its way is still saved
            pass
        problem = ""
        for save in (*(t.close for t in rec.tables), rec.save_info):
            try:
                save()
            except OSError as e:
                problem = f"Some data could not be saved: {e.strerror or e}"
        rec.problem = problem
        upload(os.path.dirname(rec.folder))
        return rec

    def _write(self):
        n = 0
        while not self.closing.wait(0.25):
            rec, n = self.active, n + 1
            if rec is None:
                continue
            try:
                rec.reading()
                if n % 4 == 0:
                    rec.flush()
                    rec.problem = ""
                if n % 40 == 0:
                    rec.full = shutil.disk_usage(rec.folder).free < MIN_FREE
            except OSError as e:
                rec.problem = f"Cannot save, will keep trying: {e.strerror or e}"

    def close(self):
        rec = self.stop()
        self.closing.set()
        self.wake.set()
        return rec
