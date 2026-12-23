"""The remote X/Y steps of PearlStage, on the API's simulated controllers. No hardware.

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


class RemoteSteps(unittest.TestCase):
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
        cls.app.destroy()
        cls.dir.cleanup()

    def web(self, path, body=None, headers=None):
        """One request from another thread, while the window keeps running -> (code, answer)."""
        out = []

        def ask():
            req = urllib.request.Request(f"http://127.0.0.1:{self.port}/api/v1/{path}", None if body is None else json.dumps(body).encode(),
                                         {"X-Universal-Control": "1"} if headers is None else headers)
            try:
                with urllib.request.urlopen(req, timeout=10) as r:
                    out.append((r.status, json.loads(r.read())))
            except urllib.error.HTTPError as e:
                text = e.read()
                out.append((e.code, json.loads(text) if text.startswith(b"{") else {}))
        t = threading.Thread(target=ask)
        t.start()
        self.until(lambda: not t.is_alive())
        return out[0]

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


if __name__ == "__main__":
    unittest.main()
