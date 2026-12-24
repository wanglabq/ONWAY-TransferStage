"""The remote steps of PearlStage, on the API's simulated controllers. No hardware.

  python StageControl/test_remote.py      needs Node.js and onway-3-axis-long-range next to this repository
"""
import json
import os
import socket
import sys
import tempfile
import threading
import time
import unittest
import urllib.error
import urllib.request
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import PearlStage as ps  # noqa: E402

CONFIG = """[Hardware]
port_x = SIM
port_y = SIM
[Motion]
limits_x =
limits_y =
[ZR]
port = SIM
[Keyboard]
enabled = false
[MQTT]
enabled = false
[Status]
api_port = {port}
save_log = false
[Display]
mirror_y = true
"""


class Window(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.TemporaryDirectory()
        with socket.socket() as s:
            s.bind(("127.0.0.1", 0))
            cls.port = s.getsockname()[1]
        ps.CONFIG_PATH = os.path.join(cls.dir.name, "config.ini")
        ps.XY_POSITION_PATH = os.path.join(cls.dir.name, "xy_position.json")
        with open(ps.CONFIG_PATH, "w", encoding="utf-8") as f:
            f.write(CONFIG.format(port=cls.port))
        ps.messagebox.askyesno = lambda *a, **k: True          # Auto Zero asks first
        cls.app = ps.PearlStageGUI()
        cls.app.update()

    @classmethod
    def tearDownClass(cls):
        cls.app._closing.set()
        cls.app.api.close()
        for job in cls.app.tk.eval("after info").split():      # or they complain in the next window
            cls.app.after_cancel(job)
        cls.app.destroy()
        cls.dir.cleanup()

    def web(self, path, body=None, headers=None):
        """One request from another thread, while the window keeps running -> (code, answer)."""
        t, out = self.ask(path, body, headers)
        self.until(lambda: not t.is_alive())
        return out[0]

    def ask(self, path, body=None, headers=None):
        """The same without running the window -> thread, list for (code, answer)."""
        out = []

        def ask():
            req = urllib.request.Request(f"http://127.0.0.1:{self.port}/api/{path if path.startswith('inputs') else 'v1/' + path}", None if body is None else json.dumps(body).encode(),
                                         {"X-Universal-Control": "1"} if headers is None else headers)
            try:
                with urllib.request.urlopen(req, timeout=10) as r:
                    out.append((r.status, json.loads(r.read())))
            except urllib.error.HTTPError as e:
                text = e.read()
                out.append((e.code, json.loads(text) if text.startswith(b"{") else {}))
        t = threading.Thread(target=ask)
        t.start()
        return t, out

    def until(self, ready, seconds=60):
        end = time.monotonic() + seconds
        while not ready():
            self.assertLess(time.monotonic(), end, "timed out")
            self.app.update()
            time.sleep(0.01)

    def remote(self, on, pair="X/Y"):
        if bool(self.app.remote[pair].get()) != on:
            self.app.remote[pair].set(on)
            self.app._on_remote(pair)

    def still(self):
        self.until(lambda: not any(self.app._busy.values()))

    def step(self, axis, delta, **more):
        return self.web("command/axis/rel", {"axis": axis, "delta": delta, **more})


class RemoteSteps(Window):
    def test_remote_steps(self):
        # Before Auto Zero there are no limits: nothing may move, even with Remote on.
        self.assertEqual(self.web("status")[1]["remote_control_enabled"], False)      # off at every start
        self.remote(True)
        code, answer = self.step("X", 0.5)
        self.assertEqual(code, 409)
        self.assertIn("not confirmed", answer["error"])

        self.app.auto_zero()
        self.assertIn("Auto Zero", self.step("X", 0.5)[1]["error"])
        self.until(lambda: not self.app._auto_zeroing.is_set() and all(self.app._xy_known.values()))
        self.still()

        # A step goes the way the readout shows, also for the mirrored axis.
        for ax, delta in (("X", 0.5), ("Y", 0.5), ("Y", -1.25)):
            before = self.web("status")[1]["data"][f"{ax}_position"]
            self.assertEqual(self.step(ax, delta)[0], 200)
            self.still()
            self.assertAlmostEqual(self.web("status")[1]["data"][f"{ax}_position"] - before, delta, places=3)
        self.assertEqual(self.web("command/axis/abs", {"axis": "X", "position": 0})[0], 200)
        self.still()

        here = self.web("status")[1]
        for body, why in (({"axis": "Z", "delta": 0.01}, "Remote Z/R is off"), ({"axis": "R", "delta": 1}, "Remote Z/R is off"),
                          ({"axis": "Q", "delta": 1}, "axis must be"), ({"axis": "X", "delta": 3.5}, "at most"),
                          ({"axis": "X", "delta": "1"}, "number"), ({"axis": "X", "delta": True}, "number"), ({"axis": "X", "delta": 0}, "0"), ({"axis": "X"}, "number")):
            code, answer = self.web("command/axis/rel", body)
            self.assertEqual((code, answer["accepted"]), (409, False), body)
            self.assertIn(why, answer["error"])

        # Up to the limit, never past it.
        hi = here["limits"]["X"][1]
        while hi - self.app._shown("X") > 3:
            self.assertEqual(self.step("X", 3)[0], 200)
            self.still()
        self.assertIn("outside the travel limits", self.step("X", 3)[1]["error"])

        self.check_z_and_r()

        # One at a time; Stop ends it; Stop in the window and Lock switch Remote off.
        self.assertEqual(self.step("X", -3)[0], 200)
        self.assertIn("still moving", self.step("Y", 1)[1]["error"])
        self.assertEqual(self.web("command/stop_all", {})[0], 200)
        self.still()
        self.app._stop_all_button()
        self.assertIn("off", self.step("X", -1)[1]["error"])
        self.remote(True)
        self.app._toggle_lock()
        self.assertFalse(self.web("status")[1]["remote_control_enabled"])
        self.app._toggle_lock()

        # Only this program's clients: no header, a web page, or rubbish get nothing.
        self.remote(True)
        for headers in ({}, {"X-Universal-Control": "1", "Origin": "http://evil.example"}):
            self.assertEqual(self.web("command/axis/rel", {"axis": "X", "delta": -1}, headers)[0], 403)
        self.assertEqual(self.web("command/axis/rel", [1])[0], 400)
        self.assertEqual(self.web("command/axis/hold", {"axis": "X"})[0], 404)
        self.assertEqual(self.app._remote_axes(), ["X", "Y"])
        self.assertTrue(any("remote" in e["text"] for e in self.app._inputs))         # the recorder sees them

    def check_z_and_r(self):
        self.remote(False)
        self.remote(True, "Z/R")
        self.assertIn("Remote X/Y is off", self.step("X", 0.1)[1]["error"])       # each pair has its own switch
        for axis, delta in (("Z", 0.05), ("Z", 0.05), ("Z", -0.01), ("Z", -0.0005), ("R", 1.5), ("R", -0.25)):
            before = self.web("status")[1]["data"][f"{axis}_position"]
            time.sleep(0.45)
            self.assertEqual(self.step(axis, delta), (200, {"ok": True, "accepted": True, "command": "axis/rel", "error": ""}))
            self.still()
            self.assertAlmostEqual(self.web("status")[1]["data"][f"{axis}_position"] - before, delta, places=4)
        self.app._remote_zr_t = time.monotonic()
        self.assertIn("too soon", self.step("Z", 0.001)[1]["error"])
        time.sleep(0.45)
        for axis, delta, why in (("Z", -0.011, "Z down is at most"), ("Z", 0.06, "at most"), ("R", 3, "at most"), ("Z", 0.00001, "0")):
            self.assertIn(why, self.step(axis, delta)[1]["error"])
        # Z starts at 0 on the simulator: never below its limit.
        while self.app._shown("Z") >= 0.01:
            time.sleep(0.45)
            self.step("Z", -0.01)
            self.still()
        time.sleep(0.45)
        self.assertIn("outside the travel limits", self.step("Z", -0.01)[1]["error"])
        self.app._stop_all_button()
        self.assertEqual(self.web("status")[1]["remote_axes"], [])
        self.remote(True)


class StopsAndFaults(Window):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.app.auto_zero()
        cls.until(cls("setUp"), lambda: not cls.app._auto_zeroing.is_set() and all(cls.app._xy_known.values()))

    def setUp(self):
        self.app.api.move_to("z", 1.0)
        self.until(lambda: self.app._shown("Z") == 1.0 and not any(self.app._busy.values()))
        self.remote(True)
        self.remote(True, "Z/R")
        self.app._remote_zr_t = 0.0

    def status(self):
        return self.web("status")[1]

    def wait(self, seconds):
        end = time.monotonic() + seconds
        self.until(lambda: time.monotonic() > end)

    def fault(self, name, new):
        """The bridge call `name` replaced by new(the real one, *args), until the end of the test."""
        real = getattr(self.app.api, name)
        patch = mock.patch.object(self.app.api, name, lambda *a: new(real, *a))
        patch.start()
        self.addCleanup(patch.stop)

    def test_stop_drops_a_step_that_waits(self):
        before = self.status()
        step, answer = self.ask("command/axis/rel", {"axis": "Z", "delta": 0.05})
        time.sleep(0.3)                                # the window is held up, the step waits
        stop, stopped = self.ask("command/stop_all", {})
        stop.join()
        self.assertEqual((stopped[0][0], stopped[0][1]["ok"]), (200, True))
        self.until(lambda: not step.is_alive())
        self.wait(0.5)
        self.assertEqual(self.app._shown("Z"), 1.0)
        self.assertEqual(answer[0][0], 409)
        self.assertIn("stopped", answer[0][1]["error"])
        after = self.status()
        self.assertEqual(after["stops"], before["stops"] + 1)
        self.assertEqual(after["remote_axes"], ["X", "Y", "Z", "R"])        # a program's Stop leaves Remote on
        self.assertEqual(self.step("Z", 0.01)[0], 200)                       # and a new step is a new step

    def test_stop_overtaken_by_the_step(self):
        def late(real, *args):                         # the Stop reaches the controller before the move
            self.app.stop_all()
            real(*args)
        self.fault("move_to", late)
        code, answer = self.step("Z", 0.05)
        self.wait(0.8)
        self.assertLess(self.app._shown("Z"), 1.03)
        self.assertEqual(code, 409)
        self.assertIn("stopped", answer["error"])

    def test_every_stop_counts_and_every_button_switches_remote_off(self):
        lock = self.app._toggle_lock
        for stop in (self.app._stop_all_button, self.app._stop_xy_button, lambda: self.app._zr_stop_button("Z"),
                     lambda: self.app._zr_stop_button("R"), lock):
            self.remote(True)
            self.remote(True, "Z/R")
            before = self.status().get("stops")
            stop()
            now = self.status()
            self.assertEqual(now["remote_axes"], [])
            self.assertEqual(now["stops"], before + 1)
        lock()                                         # unlock is not a Stop
        self.assertEqual(self.status()["stops"], before + 1)

    def test_stop_that_failed_says_so(self):
        def broken(real, *args):
            raise ps.StageError("no reply to stop")
        self.fault("stop", broken)
        code, answer = self.web("command/stop_all", {})
        self.assertEqual((code, answer["ok"]), (502, False))
        self.assertIn("no reply to stop", answer["error"])

    def test_axis_that_cannot_be_read(self):
        def no_z(real):
            return {**real(), "z": {"error": "no answer"}}

        def nothing(real):
            raise ps.StageError("no answer")
        for broken, dead in ((no_z, "Z"), (nothing, "XYZR")):
            with self.subTest(dead=dead):
                self.fault("positions", broken)
                self.wait(0.3)
                now, inputs = self.status(), self.web("inputs")[1]
                self.assertFalse(now["ok"])
                for ax in "XYZR":
                    self.assertEqual(now["data"][f"{ax}_position"] is None, ax in dead)
                    self.assertEqual(inputs["position"][ax] is None, ax in dead)
                for ax in "XZ":
                    self.assertIn("cannot be read", self.step(ax, 0.01)[1]["error"])
                self.assertEqual(self.app.pos_var["Z"].get(), "+1.0000 ?")
                code, answer = self.web("command/stop_all", {})              # the API passes over a Z/R that is gone
                self.assertEqual(code, 502)
                self.assertIn("Z/R", answer["error"])
                self.doCleanups()
                self.wait(0.3)
                self.assertTrue(self.status()["ok"])
                self.assertEqual(self.app.pos_var["Z"].get(), "+1.0000")
                self.assertEqual(self.step("X", 0.01)[0], 200)
                self.still()

    def test_zr_restart(self):
        start = self.status().get("z_run")
        self.app._zr_move_to("Z", 1.2, "ABS")          # ordinary moves are no restart
        self.app._zr_move_to("R", self.app._zr_pos("R") + 1, "ABS")
        self.wait(0.3)
        self.still()
        self.app._zr_hold("Z", -1)
        self.wait(0.5)
        self.app._zr_release("Z")
        self.wait(0.3)
        now = self.status()
        self.assertEqual((now.get("z_run"), now["remote_axes"]), (start, ["X", "Y", "Z", "R"]))

        # The counter starts again at 0 and a step still comes from the old height.
        self.app.api.call("setZero", axis="z", value=0)
        self.app._remote_step("axis/rel", {"axis": "Z", "delta": 0.01}, self.app.stops)
        self.wait(1.5)
        self.assertLess(self.app._shown("Z"), 0.1)
        now = self.status()
        self.assertNotEqual(now["z_run"], start)
        self.assertEqual(now["remote_axes"], ["X", "Y"])
        self.assertFalse(self.app.remote["Z/R"].get())                       # the switch in the window too

        self.remote(True, "Z/R")
        self.app._on_api_event({"event": "reconnected", "axis": "z"})
        self.assertNotEqual(self.status()["z_run"], now["z_run"])
        self.assertIn("Remote Z/R is off", self.step("Z", 0.01)[1]["error"])

    def test_answer_when_the_window_is_late(self):
        patch = mock.patch.object(ps, "REMOTE_WAIT_S", 0.3)
        patch.start()
        self.addCleanup(patch.stop)
        t, out = self.ask("command/axis/rel", {"axis": "Z", "delta": 0.01})
        t.join()                                       # the window never took it
        self.wait(0.5)
        self.assertEqual(out[0][0], 503)
        self.assertIn("dropped", out[0][1]["error"])
        self.assertEqual(self.app._shown("Z"), 1.0)

        def slow(real, *args):
            time.sleep(0.8)
            real(*args)
        self.fault("move_to", slow)
        code, answer = self.step("Z", 0.01)
        self.wait(0.6)
        self.assertEqual(self.app._shown("Z"), 1.01)   # it did move
        self.assertEqual((code, answer["ok"]), (503, False))
        self.assertIn("may still move", answer["error"])


if __name__ == "__main__":
    unittest.main()
