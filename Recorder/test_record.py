"""Run: python -m unittest test_record   (in this folder; needs no hardware, takes about 20 s)"""
import csv
import json
import os
import tempfile
import threading
import time
import unittest
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from unittest import mock
from urllib.parse import parse_qs, urlsplit

import names as nm
import PearlRecorder
import record


class Fake:
    """A program that answers on a local port. answer(path, query) -> (status, body, headers)"""

    def __init__(self, answer, port=0):
        class Handler(BaseHTTPRequestHandler):
            def do_GET(self):
                url = urlsplit(self.path)
                status, body, headers = answer(url.path, {k: v[0] for k, v in parse_qs(url.query).items()})
                body = body if isinstance(body, bytes) else json.dumps(body).encode()
                self.send_response(status)
                for k, v in {"Content-Length": str(len(body)), **headers}.items():
                    self.send_header(k, v)
                self.end_headers()
                self.wfile.write(body)

            def log_message(self, *args):
                pass
        self.server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
        self.port = self.server.server_address[1]
        threading.Thread(target=self.server.serve_forever, daemon=True).start()

    def close(self):
        self.server.shutdown()
        self.server.server_close()


class FakeStage:
    def __init__(self, run="A", port=0, old=False):
        self.run, self.entries, self.old, self.x = run, [], old, 1.25
        self.fake = Fake(self.answer, port)

    def add(self, text, kind="input", t=None, **more):
        self.entries.append({**dict(n=len(self.entries) + 1, time=t or time.time(), kind=kind, axis="X", action="step",
                                    value=0.1, unit="mm", text=text), **more})

    def answer(self, path, q):
        if path == "/api/status":
            return 200, dict(x_position=self.x, y_position=2, z_position=3, r_position=4), {}
        if self.old:
            return 404, {}, {}
        new = [e for e in self.entries if q.get("run") != self.run or e["n"] > int(q["after"])]
        return 200, dict(run=self.run, inputs=new, unknown=[], position=dict(X=self.x, Y=2, Z=3, R=4)), {}


def wait_for(test, what, seconds=12):
    end = time.monotonic() + seconds
    while not what():
        if time.monotonic() > end:
            test.fail("not in time")
        time.sleep(0.02)


class Programs(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.addCleanup(self.dir.cleanup)
        self.temp = dict(Temperature=25.0, SetTemperature=30.0, Power=5.0, P=10.0)
        self.camera_ok = True
        self.fakes = [Fake(self.camera), Fake(lambda p, q: (200, self.temp, {}))]
        self.stage = FakeStage()
        patch = mock.patch.object(record, "CAMERA_URL", f"http://127.0.0.1:{self.fakes[0].port}")
        patch.start()
        self.addCleanup(patch.stop)
        self.ini("stage", f"[Status]\napi_port = {self.stage.fake.port}\n")
        self.temp_ini("C:/logs")
        self.recorder = record.Recorder(self.path("stage"), self.path("temp"))
        self.addCleanup(lambda: [f.close() for f in (*self.fakes, self.stage.fake)])
        self.addCleanup(self.recorder.close)
        wait_for(self, lambda: all(s.ok for s in self.recorder.sources))

    def path(self, name):
        return os.path.join(self.dir.name, name + ".ini")

    def ini(self, name, text):
        with open(self.path(name), "w", encoding="utf-8") as f:
            f.write(text)

    def temp_ini(self, folder):
        self.ini("temp", f"[General]\napi_port = {self.fakes[1].port}\n[Logging]\ndirectory = {folder}\n"
                         "[MQTT]\npassword = never-read\n")

    def camera(self, path, q):
        if path == "/v1/status":
            return 200, dict(live=self.camera_ok), {}
        if not self.camera_ok:
            return 409, {}, {}
        now = datetime.now().astimezone().isoformat(timespec="milliseconds")
        return 200, b"JPEG" + q["max"].encode(), {"X-Frame-Metadata": json.dumps(
            dict(received_at=now, tags={"Exposure-ms": 20.0, "Gain": 0}, picture=dict(width=8, height=6)))}

    def start(self, every=0.5, **kw):
        return self.recorder.start(os.path.join(self.dir.name, "out"), every=every, **kw)

    def table(self, rec, name):
        with open(os.path.join(rec.folder, name), encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f))


class RecorderTest(Programs):
    def test_everything_in_one_folder(self):
        self.stage.add("before the start", t=time.time() - 1)
        rec = self.start(name="flake: 3/4")
        self.stage.add("X step +100 \u00b5m")
        time.sleep(1.0)
        self.temp["SetTemperature"], self.temp["P"] = 80.0, 12.0
        self.temp_ini("C:/other")
        time.sleep(1.2)
        self.stage.add("last moment")
        self.recorder.stop()
        self.assertTrue(os.path.basename(rec.folder).endswith(" flake 3 4"))
        rows = self.table(rec, "inputs.csv")
        inputs = [r["text"] for r in rows if r["kind"] == "input"]
        self.assertEqual(sorted(inputs), sorted(["X step +100 \u00b5m", "Setpoint 30 -> 80 \u00b0C", "P 10 -> 12",
                                                 "Log folder C:/logs -> C:/other", "last moment"]))
        step = next(r for r in rows if r["text"].startswith("X step"))
        self.assertEqual((step["program"], step["axis"], step["value"], step["unit"], step["x_mm"], step["temperature_c"]),
                         ("Stage", "X", "0.1", "mm", "1.25", "25.0"))
        self.assertLess(float(step["elapsed_s"]), 0.5)
        pictures = self.table(rec, "pictures.csv")
        self.assertIn(len(pictures), (4, 5, 6))
        for p in pictures:
            with open(os.path.join(rec.folder, p["file"]), "rb") as f:
                self.assertEqual(f.read(), b"JPEG8192")
        self.assertEqual(len(os.listdir(os.path.join(rec.folder, "pictures"))), len(pictures))
        self.assertGreaterEqual(len(self.table(rec, "readings.csv")), 2)
        with open(os.path.join(rec.folder, "info.json"), encoding="utf-8") as f:
            info = json.load(f)
        self.assertEqual((info["pictures"], info["inputs"], info["pictures_missed"]), (len(pictures), 5, 0))
        self.assertTrue(info["stopped"])
        for name in os.listdir(rec.folder):
            if os.path.isfile(os.path.join(rec.folder, name)):
                with open(os.path.join(rec.folder, name), encoding="utf-8") as f:
                    self.assertNotIn("never-read", f.read())

    def test_programs_come_and_go(self):
        rec = self.start()
        self.stage.add("first")
        self.camera_ok = False
        wait_for(self, lambda: rec.missed >= 2 and rec.input_count == 1)
        saved, port = rec.pictures.rows, self.stage.fake.port
        self.stage.fake.close()
        wait_for(self, lambda: self.recorder.stage.ok is False)
        self.assertEqual(self.recorder.stage.values, {})
        self.stage = FakeStage("B", port)
        self.stage.add("after opening again")        # number 1 again, in a new run
        self.camera_ok = True
        wait_for(self, lambda: rec.input_count == 2 and rec.pictures.rows > saved)
        self.recorder.stop()
        text = [r["text"] for r in self.table(rec, "inputs.csv")]
        for expected in ("first", "after opening again", "Camera: Live view has stopped", "Stage: Not open"):
            self.assertIn(expected, text)

    def test_older_stage_window(self):
        self.stage.old = True
        wait_for(self, lambda: self.recorder.stage.ok is None)
        self.assertEqual(self.recorder.stage.values["x_mm"], 1.25)

    def test_other_program_on_the_temperature_port(self):
        self.temp = dict(x_position=1)
        wait_for(self, lambda: self.recorder.temperature.ok is False)

    def test_two_recordings_do_not_mix(self):
        first = self.start(name="a")
        self.stage.add("one")
        time.sleep(0.5)
        self.recorder.stop()
        self.stage.add("between")
        time.sleep(1.2)
        second = self.start(name="a")
        self.stage.add("two")
        self.recorder.stop()
        self.assertNotEqual(first.folder, second.folder)
        for rec, text in ((first, "one"), (second, "two")):
            self.assertEqual([r["text"] for r in self.table(rec, "inputs.csv") if r["kind"] == "input"], [text])

    def test_picture_that_cannot_be_saved(self):
        rec = self.start()
        wait_for(self, lambda: rec.pictures.rows >= 1)
        os.rename(os.path.join(rec.folder, "pictures"), os.path.join(rec.folder, "gone"))
        wait_for(self, lambda: rec.missed >= 1)
        self.assertIn("cannot be saved", self.recorder.camera.text)
        os.rename(os.path.join(rec.folder, "gone"), os.path.join(rec.folder, "pictures"))
        n = rec.pictures.rows
        wait_for(self, lambda: rec.pictures.rows > n)


    def test_names(self):
        names = dict(project="P1", device="", flake="F1", on_the_stamp=["F2", "F3"])
        rec = self.start(name="x")
        rec.save_names(names, nm.line(names))
        self.recorder.stop()
        with open(os.path.join(rec.folder, "names.json"), encoding="utf-8") as f:
            self.assertEqual(json.load(f), names)
        self.assertIn("Names: project P1, flake F1, on_the_stamp F2, F3", [r["text"] for r in self.table(rec, "inputs.csv")])

    def test_names_that_cannot_be_written(self):
        rec = self.start()
        os.mkdir(os.path.join(rec.folder, "names.json"))      # a folder of that name is in the way
        rec.save_names(dict(flake="F1"), "Names: flake F1")
        before = rec.pictures.rows
        wait_for(self, lambda: rec.pictures.rows > before)
        self.recorder.stop()
        text = [r["text"] for r in self.table(rec, "inputs.csv")]
        self.assertIn("Names: flake F1", text)
        self.assertTrue(any(t.startswith("names.json could not be written") for t in text))


class NamesTest(unittest.TestCase):
    def test_flake_from_its_photo(self):
        for name, flake in (("26-12-23_BN2_Flake4_M100_BoLeft_7X_10Y_.JPG", "26-12-23_BN2_Flake4"),
                            ("Darkfield 26-12-23_BN2_Flake12.jpg", "26-12-23_BN2_Flake12"),
                            ("261223_BN_a2_003_F04_M5.jpg", "261223_BN_a2_003_F04"), ("graphite7_M50_.jpg", "graphite7")):
            self.assertEqual(nm.flake_of(os.path.join("W:", "Flakes", name)), flake)

    def test_device_from_its_folder(self):
        chip = r"W:\Collab_Projects\20260908tMoTe2\Thermoelectric_tMoTe2\ANM-23\ANM-23b"
        self.assertEqual(nm.device_of(chip), ("20260908tMoTe2", "ANM-23b", chip, ""))
        self.assertEqual(nm.device_of(chip + "_Dead\\11BottomTransfer"),
                         ("20260908tMoTe2", "ANM-23b", chip + "_Dead", "11BottomTransfer"))
        self.assertEqual(nm.device_of(r"D:\x\ANM-1")[:2], ("", "ANM-1"))
        for wrong in (r"W:\Collab_Projects", r"W:\Collab_Projects\20260908tMoTe2", r"D:\two words", "W:\\"):
            self.assertRaises(ValueError, nm.device_of, wrong)

    def test_title(self):
        names = dict(flake="26-12-23_BN2_Flake4", project="20260908tMoTe2", device="ANM-25b")
        self.assertEqual(nm.title("manual pickup", names), "manual pickup 26-12-23_BN2_Flake4 20260908tMoTe2 ANM-25b")
        self.assertEqual(nm.title("", {}), "")
        self.assertEqual(nm.title("manual pickup", {**names, "project": "p" * 60}), "manual pickup 26-12-23_BN2_Flake4 ANM-25b")
        self.assertEqual(nm.title("manual pickup", {**names, "device": "d" * 60, "project": ""}), "manual pickup 26-12-23_BN2_Flake4")
        for names in ({}, names):
            long = nm.title("w" * 200, names)
            self.assertTrue(long.startswith("www") and long.endswith(names.get("flake", "")) and len(long) <= nm.LONGEST)


class WindowTest(Programs):
    """The window with the real recorder and pretended programs."""

    def setUp(self):
        super().setUp()
        home = mock.patch.object(PearlRecorder.box, "HOME", self.path("home"))       # never the real sign-in
        home.start()
        self.addCleanup(home.stop)
        self.recorder.close()
        with open(self.path("recorder"), "w", encoding="utf-8") as f:
            f.write(f"[Recorder]\nfolder = {os.path.join(self.dir.name, 'out')}\npicture_every_s = 0.5\n"
                    f"[Sources]\nstage_config = {self.path('stage')}\ntemp_config = {self.path('temp')}\n")
        self.open()
        self.addCleanup(self.shut)

    def open(self):
        self.window = PearlRecorder.RecorderWindow(self.path("recorder"))
        self.recorder = self.window.recorder
        self.until(lambda: all(s.ok for s in self.recorder.sources))

    def shut(self):
        if not self.window.closed:
            for job in self.window.tk.splitlist(self.window.tk.call("after", "info")):
                self.window.after_cancel(job)
            self.window._close()

    def until(self, what):
        def look():
            self.window.update()
            return what()
        wait_for(self, look)

    def record(self):
        w = self.window
        w._start_stop()
        self.until(lambda: w.recorder.active and not w.busy)
        rec = w.rec
        self.until(lambda: rec.pictures.rows and w.called.cget("text") == os.path.basename(rec.folder))
        w._start_stop()
        self.until(lambda: not w.recorder.active and not w.busy)
        return rec

    def names(self, rec):
        with open(os.path.join(rec.folder, "names.json"), encoding="utf-8") as f:
            return json.load(f)

    def test_a_named_recording_and_the_next_one(self):
        w = self.window
        photo = r"W:\Flakes\26-12-23_BN2_Flake4_M100_x_.JPG"
        device = r"W:\Collab_Projects\20260908tMoTe2\T\ANM-25\ANM-25b"
        with mock.patch.object(PearlRecorder.filedialog, "askopenfilename", return_value=photo.replace("\\", "/")):
            w.photo_btn.invoke()
        with mock.patch.object(PearlRecorder.filedialog, "askdirectory", return_value=(device + r"\11BottomTransfer").replace("\\", "/")):
            w.device_btn.invoke()
        w.on_stamp.set("26-12-01_BN1_Flake1, 26-12-02_Gr3_Flake2")
        self.until(lambda: w.called.cget("text") == "<date>_<time> manual pickup 26-12-23_BN2_Flake4 20260908tMoTe2 ANM-25b")
        rec = self.record()
        self.assertTrue(os.path.basename(rec.folder).endswith(" manual pickup 26-12-23_BN2_Flake4 20260908tMoTe2 ANM-25b"))
        self.assertEqual(self.names(rec), dict(
            project="20260908tMoTe2", device="ANM-25b", flake="26-12-23_BN2_Flake4", flake_photo=photo,
            on_the_stamp=["26-12-01_BN1_Flake1", "26-12-02_Gr3_Flake2"], device_folder=device, device_step="11BottomTransfer"))
        self.assertEqual(tuple(self.names(rec)), nm.KEYS)
        # The next one, also after the window was closed: same device, no old flake. Another device has no old folder.
        self.assertEqual((w.flake.get(), w.on_stamp.get(), w.device.get()), ("", "", "ANM-25b"))
        self.shut()
        self.open()
        w = self.window
        self.assertEqual((w.names_now()["device_folder"], w.project.get(), w.flake.get()), (device, "20260908tMoTe2", ""))
        w.device.set("ANM-26a")
        w.flake.set("26-12-23_BN2_Flake4")
        names = self.names(self.record())
        self.assertEqual((names["device"], names["device_folder"], names["flake_photo"]), ("ANM-26a", "", ""))

    def test_without_names(self):
        rec = self.record()
        self.assertTrue(os.path.basename(rec.folder).endswith(" manual pickup"))
        self.assertFalse(os.path.exists(os.path.join(rec.folder, "names.json")))

    def test_what_is_no_name(self):
        w = self.window
        for entry in w.name_entries[:4]:
            entry.insert(0, "a/b")
            self.assertEqual(entry.get(), "")
        with mock.patch.object(PearlRecorder.filedialog, "askdirectory", return_value="W:/Collab_Projects/P1"):
            w.device_btn.invoke()
        self.assertIn("not the folder of a device", w.message)
        with mock.patch.object(PearlRecorder.filedialog, "askopenfilename", return_value="W:/a photo.jpg"):
            w.photo_btn.invoke()
        self.assertIn("tells no flake", w.message)
        self.assertEqual((w.device.get(), w.flake.get()), ("", ""))


class TableTest(unittest.TestCase):
    def test_rows_wait_for_a_blocked_file(self):
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, "t.csv")
            table = record.Table(path, ("a", "b"))
            table.flush()
            table.add((1, None))
            real = open

            def blocked(name, *args):
                if name == path:
                    raise PermissionError("in use")
                return real(name, *args)
            with mock.patch("builtins.open", blocked):
                self.assertRaises(OSError, table.flush)
                table.add((2, "\u00b5"))
                table.close()
            with open(os.path.join(folder, "t (rest).csv"), encoding="utf-8", newline="") as f:
                self.assertEqual(list(csv.reader(f)), [["1", ""], ["2", "\u00b5"]])


if __name__ == "__main__":
    unittest.main()
