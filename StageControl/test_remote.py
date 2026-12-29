"""The remote steps of PearlStage, on the API's simulated controllers. No hardware.

  python StageControl/test_remote.py      needs Node.js and onway-3-axis-long-range next to this repository
                                          (or in the folder PEARL_API_DIR), branch fix/mcc4-hang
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
port_x = {ports}
port_y = {ports}
[Motion]
limits_x =
limits_y =
[ZR]
{zr}
[Api]
api_dir = {api_dir}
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
    zr, ports, files = "port = SIM", "SIM", {}         # files: what is there at the start

    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.TemporaryDirectory()
        with socket.socket() as s:
            s.bind(("127.0.0.1", 0))
            cls.port = s.getsockname()[1]
        cls.port_chosen()
        ps.CONFIG_PATH = os.path.join(cls.dir.name, "config.ini")
        ps.XY_POSITION_PATH = os.path.join(cls.dir.name, "xy_position.json")
        ps.XY_EDGES_PATH = os.path.join(cls.dir.name, "xy_edges.json")         # else a test on Pearl would write over what Auto Zero has measured there
        for name, data in cls.files.items():
            with open(os.path.join(cls.dir.name, name), "w") as f:
                json.dump(data, f)
        with open(ps.CONFIG_PATH, "w", encoding="utf-8") as f:
            f.write(CONFIG.format(port=cls.port, zr=cls.zr, ports=cls.ports, api_dir=os.environ.get("PEARL_API_DIR", "")))
        ps.messagebox.askyesno = lambda *a, **k: True          # Auto Zero asks first
        cls.app = ps.PearlStageGUI()
        cls.app.update()

    @classmethod
    def port_chosen(cls):
        pass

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

    def remote(self, on, pair="X/Y"):
        if bool(self.app.remote[pair].get()) != on:
            self.app.remote[pair].set(on)
            self.app._on_remote(pair)

    def still(self):
        self.until(lambda: not any(self.web("status")[1]["data"][f"{ax}_busy"] for ax in "XYZR"))

    def step(self, axis, delta, **more):
        return self.web("command/axis/rel", {"axis": axis, "delta": delta, **more})


class AutoZeroStrip(Window):
    """Orange while it runs, green when it has finished, red if it was stopped."""

    def strip(self):
        self.app._show_zero()
        self.state = self.web("status")[1]["auto_zero"]
        return self.app.zero_strip.cget("text"), str(self.app.zero_strip.cget("bg"))

    def test_strip(self):
        app, panel = self.app, ps.T["panel"]
        self.until(lambda: "needed: the position of X and Y" in self.strip()[0])
        self.assertEqual((self.strip()[1], self.state), (panel, "needed"))

        app.auto_zero()                                        # stopped half way
        self.until(lambda: app._zero_step != "starting")
        text, colour = self.strip()
        self.assertIn("IS RUNNING", text)
        self.assertEqual(self.state, "running")
        self.assertRegex(text, "[XY] ")                         # both run at once: it names the one that spoke last
        self.assertEqual((colour, app.autozero_btn.cget("text")), (ps.ui.BUSY_BG, "Zeroing..."))
        app.stop_all()
        self.until(lambda: not app._auto_zeroing.is_set())
        text, colour = self.strip()
        self.assertIn("NOT FINISHED", text)
        self.assertEqual(self.state, "stopped")
        self.assertEqual((colour, app.autozero_btn.cget("text")), (ps.T["accent2"], "Auto Zero"))

        for limit, wide in (("EDGE_OFF_MIN", -9), ("EDGE_OFF_MAX", 9)):      # the simulated travel does not fit the bench table, and an old scale would stay
            patch = mock.patch.object(ps, limit, wide)
            patch.start()
            self.addCleanup(patch.stop)
        app.auto_zero()                                        # to the end
        seen = set()
        self.until(lambda: seen.add(self.strip()[0].split("   ")[1][0]) or not app._auto_zeroing.is_set())
        self.assertTrue({"X", "Y"} & seen, seen)               # both run at once, and it names the one that spoke last
        self.until(lambda: all(app._xy_known.values()))
        text, colour = self.strip()
        self.assertIn("FINISHED at", text)
        self.assertEqual(self.state, "done")
        self.assertIn("X and Y", text)
        self.assertEqual(colour, ps.T["accent3"])

        app._xy_position_lost("Y")                             # green must not outlive the zero
        with mock.patch.object(app, "_track_xy"):              # the simulator would confirm it again at the next read
            app._xy_known["Y"] = False
            self.assertEqual(self.strip(), ("Auto Zero needed: the position of Y is not confirmed", panel))
            self.assertEqual(self.state, "needed")

    def test_unexpected_error_is_not_running_for_ever(self):
        app = self.app
        with mock.patch.object(app, "_measure_axes", side_effect=OSError("disk")), mock.patch.object(threading, "excepthook"):
            app.auto_zero()
            self.until(lambda: not app._auto_zeroing.is_set())
        self.assertIn("NOT FINISHED", self.strip()[0])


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
            time.sleep(0.3)                            # within its tolerance the API says "at rest" one read before the end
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


class LongMoves(Window):
    """z/go and xy/go: one long move that goes on only while the other program is heard. The simulated controllers take their time."""
    ports = "SIM TIMED"

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.app.auto_zero()
        cls.until(cls("setUp"), lambda: not cls.app._auto_zeroing.is_set() and all(cls.app._xy_known.values()), 120)

    def setUp(self):
        self.until(lambda: all(self.app._read_ok.values()), 10)
        self.remote(False); self.remote(False, "Z/R")
        self.still()
        self.app._motion["Z"] = self.app.api.set_motion("z", 5.0, 5.0)         # the window has to know, or it does not believe the readings
        self.app.api.move_to("z", 5.0)
        self.until(lambda: self.app._shown("Z") == 5.0)
        self.app._motion["Z"] = self.app.api.set_motion("z", 0.3, 0.7)         # as the person has set it
        self.app._remote_zr_t = 0.0
        self.still()
        self.remote(True); self.remote(True, "Z/R")
        self.alive = None

    def tearDown(self):
        if self.alive:
            self.alive.set()

    def go(self, what="z", **body):
        """-> (code, answer). Heard from then on, until self.alive is set."""
        out = self.web(f"command/{what}/go", {"alive_s": 1.0, **({"speed": 0.2} if what == "z" else {}), **body})
        self.alive = threading.Event()

        def keep(over=self.alive):
            while not over.wait(0.2):
                self.ask(f"command/{what}/alive", {})[0].join()
        threading.Thread(target=keep, daemon=True).start()
        return out

    def own_speed(self):
        self.assertEqual(self.app.api.motion("z"), {"speed": 0.3, "accel": 0.7})

    def test_a_whole_way_in_one_move(self):
        before = self.status()
        self.assertEqual((before["z_go"], before["xy_go"]), ({"up": 1.0, "down": 0.2}, True))
        begun = time.monotonic()
        self.assertEqual(self.go(position=7.0, speed=1.0)[0], 200)
        self.assertIn("Z still moving", self.step("X", 0.1)[1]["error"])
        self.still()
        self.assertLess(time.monotonic() - begun, 4.5)          # 2 mm; in steps of 50 um it is 40 steps, 18 s
        self.assertEqual(self.status()["data"]["Z_position"], 7.0)
        self.own_speed()
        self.wait(0.4)
        self.assertEqual(self.go(position=6.9, speed=0.2)[0], 200)
        self.still()
        self.own_speed()
        self.assertEqual(self.status()["data"]["Z_position"], 6.9)
        self.wait(0.4)
        self.assertEqual(self.step("Z", -0.01)[0], 200)         # steps are as before
        self.until(lambda: self.app._shown("Z") == 6.89)
        after = self.status()
        for same in ("stops", "run", "z_run", "remote_axes"):
            self.assertEqual(after[same], before[same], same)
        self.assertFalse(any("jumped" in e["text"] or "not believed" in e["text"] for e in self.app._inputs))

    def test_halt_is_no_stop(self):
        before = self.status()
        self.go(position=3.0)
        self.wait(0.5)
        self.assertEqual(self.web("command/z/halt", {})[0], 200)
        at = self.app.api.positions()["z"]["position"] / 1e4
        self.still()
        self.assertTrue(4.7 < at < 4.95, at)
        self.assertAlmostEqual(self.app._shown("Z"), at, 3)
        self.own_speed()
        after = self.status()
        self.assertEqual((after["stops"], after["remote_axes"]), (before["stops"], before["remote_axes"]))
        self.wait(0.4)
        self.assertEqual(self.step("Z", 0.01)[0], 200)

    def test_halt_does_not_wait_for_a_window_that_is_held_up(self):
        self.go(position=3.0)
        halt, answer = self.ask("command/z/halt", {})           # the window does not run now
        halt.join(5)
        self.assertEqual(answer[0][0], 200)
        one = self.app.api.positions()["z"]["position"]
        time.sleep(0.4)
        self.assertEqual(self.app.api.positions()["z"]["position"], one)

    def test_a_halt_drops_a_go_that_waits(self):
        go, answer = self.ask("command/z/go", {"position": 3.0, "speed": 0.2, "alive_s": 1.0})
        time.sleep(0.3)
        self.ask("command/z/halt", {})[0].join()
        self.until(lambda: not go.is_alive())
        self.assertEqual(answer[0][0], 409)
        self.assertIn("halted before", answer[0][1]["error"])
        self.wait(0.5)
        self.assertEqual(self.app._shown("Z"), 5.0)

    def test_a_program_that_hangs_does_not_leave_the_stamp_coming_down(self):
        self.go(position=1.0)
        self.wait(1.5)
        self.alive.set()                                        # not heard any more
        at = self.app._shown("Z")
        self.still()
        self.assertTrue(at - 0.5 < self.app._shown("Z") < at - 0.1, (at, self.app._shown("Z")))       # 1 s at 0.2 mm/s
        self.own_speed()
        self.assertTrue(any("nobody was heard" in e["text"] for e in self.app._inputs))
        self.assertGreater(self.status()["unheard"], 0)          # so the other program knows why
        self.assertEqual(self.status()["remote_axes"], ["X", "Y", "Z", "R"])

    def test_what_a_person_does_wins(self):
        for how, off in ((self.app._stop_all_button, True), (lambda: self.app._zr_stop_button("Z"), True), (self.app._toggle_lock, True),
                         (lambda: self.remote(False, "Z/R"), True), (lambda: self.app._zr_rel("Z", 1), False)):
            self.setUp()
            stops = self.app.stops
            self.go(position=1.0)
            self.wait(0.4)
            how()
            self.alive.set()
            self.still()
            self.wait(0.3)
            self.assertGreater(self.app._shown("Z"), 4.7)
            self.own_speed()
            self.assertEqual("Z" not in self.status()["remote_axes"], off)
            if self.app._is_locked():
                self.app._toggle_lock()
            self.assertGreaterEqual(self.app.stops, stops)

    def test_heights_hold_if_z_is_away_during_a_lane(self):
        """X was "a move under way": Remote Z/R went off, and all heights with it."""
        before, away = self.status(), [time.monotonic() + 1.0, time.monotonic() + 4.5]

        def without(real):
            now = real()
            return {**now, "z": {"error": "no answer"}, "r": {"error": "no answer"}} if away[0] < time.monotonic() < away[1] else now
        self.fault("positions", without)
        self.app._set_xy_speed(1.0)
        self.assertEqual(self.go("xy", axis="X", position=7.0 if before["data"]["X_position"] < 0 else -7.0)[0], 200)
        self.until(lambda: self.app._checking(), 10)
        self.assertTrue(self.app._busy["X"])
        self.until(lambda: not self.app._lost and time.monotonic() > away[1], 20)
        after = self.status()
        self.assertEqual((after["z_run"], after["remote_axes"], after["stops"]), (before["z_run"], before["remote_axes"], before["stops"]))
        self.web("command/xy/halt", {})
        self.still()

    def test_what_may_go_on_is_counted(self):
        """The other program goes on in a new move after a fault of the link, not if something holds the axis."""
        n = self.status()["unheard"]
        for again, more in ((True, 1), (False, 1), (None, 1)):
            self.app._on_api_event({"event": "goHalted", "axis": "x", "reason": "Serial exchange timed out", "again": again})
            self.assertEqual(self.status()["unheard"], n + more)

    def test_x_and_y_over_a_long_way(self):
        self.app._set_xy_speed(1.0)
        speed = min(a["mmPerSec"] for a in self.app._applied.values())
        for ax, to in (("X", 2.0), ("Y", -1.5)):
            before = self.status()["data"][f"{ax}_position"]
            begun = time.monotonic()
            self.assertEqual(self.go("xy", axis=ax, position=to)[0], 200)
            self.still()
            self.alive.set()
            self.assertAlmostEqual(self.status()["data"][f"{ax}_position"], to, 3)
            self.assertLess(time.monotonic() - begun, abs(to - before) / speed + 2)
        self.go("xy", axis="X", position=-6.0)
        self.wait(1.0)
        before = self.status()
        self.assertEqual(self.web("command/xy/halt", {})[0], 200)
        self.still()
        after = self.status()
        self.assertTrue(-1 < after["data"]["X_position"] < 1.6, after["data"]["X_position"])
        self.assertEqual((after["stops"], after["remote_axes"]), (before["stops"], before["remote_axes"]))
        self.alive.set()
        self.go("xy", axis="X", position=-6.0)
        self.wait(0.5)
        self.alive.set()                                        # not heard any more
        self.still()
        self.assertGreater(self.status()["data"]["X_position"], -2.5)

    def test_refusals(self):
        hi = self.status()["limits"]["X"][1]
        for what, body, why in (("z", {"position": 18.0}, "outside the travel"), ("z", {"position": 4.0, "speed": 0.5}, "down goes at"), ("z", {"position": 6.0, "speed": 1.5}, "up goes at"),
                                ("z", {"position": 4.0, "speed": 0}, "down goes at"), ("z", {"position": "4"}, "position must be"), ("z", {"position": 4.0, "alive_s": 60}, "alive_s must"),
                                ("z", {}, "position must be"), ("z", {"position": 5.0}, "0"), ("xy", {"axis": "X", "position": hi + 0.1}, "outside the travel"),
                                ("xy", {"axis": "R", "position": 1.0}, "axis must be"), ("xy", {"position": 1.0}, "axis must be")):
            code, answer = self.go(what, **body)
            self.alive.set()
            self.assertEqual(code, 409, body)
            self.assertIn(why, answer["error"], body)
        self.own_speed()
        self.remote(False, "Z/R")
        self.assertIn("Remote Z/R is off", self.go(position=4.0)[1]["error"])
        self.app._can_go = False                                # an older link program
        try:
            self.assertEqual((self.status()["z_go"], self.status()["xy_go"]), (None, False))
        finally:
            self.app._can_go = True


class SlowLevels(unittest.TestCase):
    """What Auto Zero has measured, and the slow levels it cannot measure."""

    def setUp(self):
        self.bench = ps.load_speed_calibration(os.path.join(ps.BASE_DIR, ps.SPEED_CAL_FILE))
        self.pulse = {"X": 9.0355e-6, "Y": 8.9031e-6}
        self.counts = {ax: {str(l): round(ps.STROKE_MM / (1.02 * self.bench[ax.lower()][l]["scale"] * self.pulse[ax])) for l in (43, 46, 47)} for ax in "XY"}

    def test_they_stay_after_auto_zero(self):
        table = ps.edge_table(self.counts["X"], self.counts["X"], self.bench["x"], self.pulse["X"])
        self.assertEqual(sorted(table), [*range(10, 20), 24, 43, 46, 47])
        self.assertAlmostEqual(table[10]["speed"] * self.pulse["X"], 0.140, 3)

    def test_the_file_of_the_first_version_still_counts(self):
        """It measured one direction. Pearl has such a file: with the new version X and Y must not lose their place before somebody presses Auto Zero."""
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, "xy_edges.json")
            with open(path, "w") as f:
                json.dump({ax: {"date": "2026-12-26 22:10:00", "counts": self.counts[ax]} for ax in "XY"}, f)
            edges, wrong = ps.load_xy_edges(path, self.bench, self.pulse)
        self.assertEqual(wrong, "")
        for ax in "XY":
            self.assertEqual(edges[ax]["entry"]["date"], "2026-12-26 22:10:00")
            for level, n in self.counts[ax].items():
                got = edges[ax]["levels"][int(level)]
                self.assertEqual(got["scale"], got["back"])
                self.assertAlmostEqual(got["scale"], ps.STROKE_MM / n / self.pulse[ax])          # as the first version had it


class FirstStart(Window):
    """The new version starts with the files that the old one has left on Pearl."""

    @classmethod
    def setUpClass(cls):
        bench = ps.load_speed_calibration(os.path.join(ps.BASE_DIR, ps.SPEED_CAL_FILE))
        cls.files = {"xy_edges.json": {ax: {"date": "D", "counts": {str(l): round(ps.STROKE_MM / (bench[ax.lower()][l]["scale"] * 1e-5)) for l in (43, 46, 47)}} for ax in "XY"},
                     "xy_position.json": {ax: {"port": "SIM", "edges": "D", "raw": 0, "pos": 123456.0, "level": 24} for ax in "XY"}}
        super().setUpClass()

    def test_x_and_y_keep_their_place_and_go_slower_if_asked(self):
        s = self.status()
        self.assertEqual(s["unknown"], [])
        self.assertAlmostEqual(s["data"]["X_position"], 1.23456)
        self.assertEqual(s["auto_zero"], "ok")
        self.assertAlmostEqual(s["xy_speed"]["range"][0], 0.96 * 0.1553, 3)        # level 10; on Pearl, with 9.04 nm per count, 0.135
        self.remote(True)
        for asked, level in ((0.15, 10), (0.25, 24), (0.5, 43)):
            self.assertEqual(self.web("command/xy/speed", {"speed": asked})[0], 200)
            now = self.status()["xy_speed"]
            self.assertEqual((now["set"], now["level"]["X"]), (asked, level))
            self.assertAlmostEqual(now["real"]["X"], self.app.bench["x"][level]["speed"] * 1e-5, 3)
            self.assertEqual(now["not_measured"], ["X", "Y"] if level < 24 else [])
        self.assertEqual(self.web("command/xy/speed", {"speed": 0.1})[0], 409)


class StopsAndFaults(Window):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.app.auto_zero()
        cls.until(cls("setUp"), lambda: not cls.app._auto_zeroing.is_set() and all(cls.app._xy_known.values()))

    def setUp(self):
        self.until(lambda: all(self.app._read_ok.values()), 10)
        self.app.api.move_to("z", 1.0)
        self.app.api.move_to("r", 0.0)
        self.until(lambda: (self.app._shown("Z"), self.app._shown("R")) == (1.0, 0.0))
        self.still()
        self.until(lambda: self.app.pos_var["Z"].get() == "+1.0000")         # the window is painted a little later
        self.until(lambda: time.time() - float(self.app._z_run) > 1)         # Remote Z/R stays off right after a restart
        self.remote(True)
        self.remote(True, "Z/R")
        self.app._remote_zr_t = 0.0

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

    def test_web_stop_answers_after_the_step_it_met(self):
        done, stop, real_stop = [], [], self.app.api.stop

        def met(real, *args):                          # the Stop comes while the step is being sent
            stop.append(self.ask("command/stop_all", {}))
            stop[0][0].join(0.4)
            done.append("answered" if stop[0][1] else "waits")
            real(*args)
            done.append("move")
        self.fault("move_to", met)
        self.fault("stop", lambda real, *a: (real_stop(*a), done.append("stop")))
        self.assertEqual(self.step("Z", 0.05)[0], 409)
        self.until(lambda: stop[0][1])
        self.assertEqual(done[:3], ["stop", "waits", "move"])                # sent at once, answered later
        self.assertEqual(done[-1], "stop")
        self.assertEqual(stop[0][1][0][0], 200)
        self.wait(0.5)
        self.assertLess(self.app._shown("Z"), 1.03)

    def test_web_stop_does_not_wait_for_a_step_that_hangs(self):
        stop, sent = [], []

        def hangs(real, *args):
            t = time.monotonic()
            stop.append(self.ask("command/stop_all", {}))
            stop[0][0].join()
            sent.append(time.monotonic() - t)
            real(*args)
        self.fault("move_to", hangs)
        self.step("Z", 0.05)
        self.assertLess(sent[0], 2)
        self.assertEqual(stop[0][1][0][0], 502)        # it cannot promise that nothing moves
        self.assertIn("may move", stop[0][1][0][1]["error"])
        self.wait(0.5)
        self.assertLess(self.app._shown("Z"), 1.03)

    def test_release_drops_a_step_that_waits(self):
        def key():
            self.app._key_jog = True
            self.app._key_jog_stop()
        for release in (self.app._release_xy, lambda: self.app._zr_release("R"), key):
            before = self.status()
            step, answer = self.ask("command/axis/rel", {"axis": "X", "delta": 0.1})
            time.sleep(0.3)
            release()
            self.until(lambda: not step.is_alive())
            self.assertEqual(answer[0][0], 409)
            self.assertIn("stopped", answer[0][1]["error"])
            after = self.status()
            self.assertEqual((after["stops"], after["remote_axes"]), (before["stops"], before["remote_axes"]))

    def test_an_api_that_is_too_old_is_named(self):
        def old(real):
            return {ax: {**st, "speed": 0} if ax in "zr" else st for ax, st in real().items()}

        def told():
            return [e for e in self.app._inputs if "fix/mcc4-hang" in e["text"]]
        self.assertFalse(told())
        self.fault("positions", old)
        self.wait(0.5)
        self.assertEqual(len(told()), 1)

    def test_step_right_after_a_manual_move(self):
        self.app._zr_move_to("Z", 1.1, "ABS")          # not seen by a read yet
        self.assertEqual(self.app._remote_step("axis/rel", {"axis": "X", "delta": 0.1}, self.app._stop_gen), "Z still moving")
        self.still()
        self.assertEqual(self.app._shown("Z"), 1.1)

    def test_read_from_before_a_move(self):
        reading, slow = threading.Event(), []          # it arrives after the move was sent

        def late(real):
            now = real()
            if not slow:
                slow.append(1)
                reading.set()
                time.sleep(0.3)
            return now
        self.fault("positions", late)
        self.until(reading.is_set)
        self.app._zr_move_to("Z", 1.15, "ABS")
        time.sleep(0.32)
        self.assertTrue(self.status()["data"]["Z_busy"])

    def test_a_step_that_a_stop_dropped_says_so(self):
        """Not "X cannot be read", which would be worth another try."""
        gen = self.app._stop_gen
        self.app.stop_all()
        with mock.patch.dict(self.app._read_ok, X=False):
            self.assertIn("stopped", self.app._remote_step("axis/rel", {"axis": "Z", "delta": 0.01}, gen))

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

    def test_speed(self):
        speed = lambda v: self.web("command/xy/speed", {"speed": v})
        lo, hi = self.status()["xy_speed"]["range"]
        for v in (0.25, 1.0, 0.5):
            before = self.status()["data"]
            self.assertEqual(speed(v)[0], 200)
            now = self.status()
            self.assertEqual(now["xy_speed"]["set"], v)
            self.assertEqual({a: now["data"][f"{a}_position"] for a in "XYZR"}, {a: before[f"{a}_position"] for a in "XYZR"})      # nothing moves
            for ax in "XY":
                self.assertAlmostEqual(self.app._applied[ax]["mmPerSec"], v, delta=0.12 * v)
            self.assertTrue(self.app.speed_boxes[v]["bg"] == ps.ui.ACTIVE_BG)                # seen in the window, and kept
            self.assertEqual(ps.load_config(ps.CONFIG_PATH)["speed_mm_s"], v)
            self.assertEqual(self.step("X", 1.0 if v != 1.0 else -1.0)[0], 200)
            self.assertIn("still moving", speed(0.75)[1]["error"])
            self.still()
            self.assertAlmostEqual(self.status()["data"]["X_position"] - before["X_position"], 1.0 if v != 1.0 else -1.0, places=3)
        self.assertTrue(any(e["axis"] == "X/Y" and e["action"] == "speed" and e["value"] == 0.5 for e in self.app._inputs))

        for v, why in ((None, "number"), ("1", "number"), (True, "number"), (0, "must be"), (-0.5, "must be"), (hi + 0.1, "must be"), (float("nan"), "number")):
            code, answer = speed(v)
            self.assertEqual(code, 409, v)
            self.assertIn(why, answer["error"])
        self.remote(False)
        self.assertIn("Remote X/Y is off", speed(1.0)[1]["error"])                       # Remote Z/R alone is not enough
        self.app._toggle_lock()
        self.remote(True)
        self.assertIn("locked", speed(1.0)[1]["error"])
        self.app._toggle_lock()
        self.assertEqual(self.status()["xy_speed"]["set"], 0.5)

        self.app._zr_hold("Z", 1)                      # the window must see the release
        self.wait(0.3)
        self.assertIn("Z still moving", self.web("command/xy/speed", {"speed": 1.0})[1]["error"])
        self.app._zr_release("Z")
        self.wait(0.3)
        self.still()

        shown = []

        def watched(real, ax, v):
            shown.append(self.app._remote_status()["xy_speed"]["set"])
            return real(ax, v)
        self.remote(True)
        self.fault("speed_mm", watched)
        self.assertEqual(speed(0.75)[0], 200)
        self.assertEqual(shown, [None, None])          # not shown before both have it
        self.doCleanups()

        def slow(real, ax, v):
            time.sleep(0.3)
            return real(ax, v)
        self.fault("speed_mm", slow)
        with mock.patch.object(ps, "REMOTE_WAIT_S", 0.3):
            code, answer = speed(0.5)
        self.assertEqual((code, answer["error"]), (503, "the speed is not confirmed, it may still change"))
        self.wait(0.8)
        self.doCleanups()
        self.assertEqual(self.status()["xy_speed"]["set"], 0.5)

        def broken(real, ax, v):
            if ax == "y":
                raise ps.StageError("no reply to speed")
            return real(ax, v)
        self.remote(True)
        self.fault("speed_mm", broken)
        code, answer = speed(1.0)
        self.assertEqual((code, answer["ok"], self.status()["xy_speed"]["set"]), (409, False, None))      # not "1.0"
        self.assertIn("no reply to speed", answer["error"])
        self.doCleanups()
        self.assertEqual(speed(0.5)[0], 200)
        self.assertEqual(self.status()["xy_speed"]["set"], 0.5)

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

    def test_time_of_the_reading(self):
        self.wait(0.3)
        self.assertLess(time.time() - self.status()["read_at"], 1)
        self.fault("positions", lambda real: {**real(), "z": {"error": "no answer"}})
        self.wait(1)
        self.assertLess(time.time() - self.status()["read_at"], 1)           # of X, Y and R; Z itself is null
        self.doCleanups()

        def nothing(real):
            raise ps.StageError("no answer")
        self.fault("positions", nothing)
        self.wait(1.5)
        self.assertGreater(time.time() - self.status()["read_at"], 1.4)

    def test_the_log_says_why_a_link_was_lost(self):
        def said(text):
            return sum(text in e["text"] for e in self.app._inputs)
        self.app._on_api_event({"event": "fault", "axis": "x", "reason": "Serial exchange timed out (Q:, 2500 ms)"})
        self.app._on_api_event({"event": "stalled", "ms": 1430})
        self.assertEqual((said("X lost contact: Serial exchange timed out (Q:, 2500 ms)"), said("stood still for 1.4 s")), (1, 1))
        self.fault("positions", lambda real: {**real(), "z": {"error": "MCC-4 did not answer state in 4000 ms"}, "r": {"error": "MCC-4 helper is not running"}})
        self.wait(1)
        self.assertEqual((said("Z/R cannot be read: MCC-4 did not answer state in 4000 ms"), said("not running")), (1, 0))

    def test_an_answer_nobody_expected_does_not_end_the_reading(self):
        self.fault("positions", lambda real: {**real(), "z": {"position": None}})
        self.wait(0.5)
        self.assertEqual((self.status()["ok"], self.status()["data"]["Z_position"]), (False, None))
        self.doCleanups()
        self.until(lambda: self.status()["ok"], 5)

    def test_a_step_waits_for_a_reading_that_is_late(self):
        before, sent, real_move = self.status(), [], self.app.api.move_to
        self.fault("move_to", lambda real, *a: (sent.append(time.monotonic()), real_move(*a)))
        came = []

        def late(real):
            time.sleep(2)
            came.append(time.monotonic())
            return real()
        self.fault("positions", late)
        self.wait(1.3)
        self.assertEqual(self.step("Z", 0.01)[0], 200)                       # late, but made
        self.assertGreater(sent[0], came[0])

        def hangs(real):
            time.sleep(5)
            raise ps.StageError("no reply")
        self.doCleanups()
        self.until(lambda: self.app._shown("Z") == 1.01, 5)
        self.fault("move_to", lambda real, *a: sent.append(a))
        self.fault("positions", hangs)
        self.wait(1.3)
        n = len(sent)
        code, answer = self.step("Z", 0.01)                                  # never sent: nothing can be under way
        self.assertEqual((code, len(sent)), (503, n))
        self.assertIn("dropped", answer["error"])
        self.doCleanups()
        self.until(lambda: time.monotonic() - self.app._read_done < 0.5 and self.app._shown("Z") == 1.01, 10)
        self.assertEqual(self.status()["z_run"], before["z_run"])

    def test_axis_left_out(self):
        def left_out(real):
            return {ax: st for ax, st in real().items() if ax != "z"}
        self.fault("positions", left_out)
        self.wait(0.3)
        self.assertIsNone(self.status()["data"]["Z_position"])
        self.assertIn("Z cannot be read", self.step("X", 0.1)[1]["error"])

    def test_axis_not_connected(self):
        with mock.patch.dict(self.app.conn, Z=False, R=False):               # it did not answer at the start
            self.assertFalse(self.status()["ok"])
            self.assertIn("cannot be read", self.step("X", 0.1)[1]["error"])
            with mock.patch.dict(self.app.active, Z=False, R=False):         # switched off in config.ini
                self.assertTrue(self.status()["ok"])
                self.assertEqual(self.step("X", 0.1)[0], 200)
                self.still()

    def test_one_read_is_published_at_once(self):
        seen, bad, track = [], [], self.app._track_xy

        def no_z(real):
            bad.append(1)
            now = real()
            return {"x": now["x"], "y": now["y"], "z": {"error": "no answer"}, "r": now["r"]}

        def tracked(*args):                            # in the middle of working through the read
            if bad:
                seen.append(self.app._remote_status()["ok"])
            track(*args)
        with mock.patch.object(self.app, "_track_xy", tracked):
            self.fault("positions", no_z)
            self.until(lambda: seen)
        self.assertFalse(seen[0])

    def test_zr_not_readable(self):
        def no_zr(real):
            return {ax: st if ax in "xy" else {"error": "no answer"} for ax, st in real().items()}
        self.app.api.move_to("z", 0.15)
        self.still()
        start = self.status()["z_run"]
        self.fault("positions", no_zr)                 # a short one only holds the steps up
        self.wait(0.5)
        self.doCleanups()
        self.wait(0.3)
        now = self.status()
        self.assertEqual((now["z_run"], now["remote_axes"]), (start, ["X", "Y", "Z", "R"]))

        self.fault("positions", no_zr)                 # unless the readout comes back somewhere else
        self.app.api.call("setZero", axis="z", value=0)
        self.wait(0.5)
        self.doCleanups()
        self.until(lambda: self.app._shown("Z") == 0, 6)
        self.app.api.call("setZero", axis="r", value=0)
        self.until(lambda: self.app._shown("R") == 0, 6)
        now = self.status()
        self.assertNotEqual(now["z_run"], start)
        self.assertEqual(now["remote_axes"], ["X", "Y"])

        self.wait(1)
        self.remote(True, "Z/R")
        with mock.patch.object(ps, "ZR_LOST_S", 0.5):
            self.fault("positions", no_zr)             # both were at 0, as after a restart: nobody can tell
            self.wait(1)
            lost = self.status()
            self.assertEqual(lost["remote_axes"], ["X", "Y"])
            self.assertNotEqual(lost["z_run"], now["z_run"])
            self.wait(1)
            self.assertEqual(self.status()["z_run"], lost["z_run"])          # once
            self.doCleanups()
            self.wait(0.3)
            self.assertEqual(self.status()["z_run"], lost["z_run"])

            self.app.api.move_to("z", 0.2)
            self.still()
            self.wait(1)
            self.remote(True, "Z/R")
            start = self.status()["z_run"]
            self.fault("positions", no_zr)             # at another height it can be told
            self.wait(1)
            self.assertFalse(self.status()["ok"])
            self.doCleanups()
            self.until(lambda: self.status()["ok"], 3)
            now = self.status()
            self.assertEqual((now["z_run"], now["remote_axes"]), (start, ["X", "Y", "Z", "R"]))

    def answers(self, *wrong):
        """The next reads of Z and R: {axis: mm or degrees instead of the real one}, one by one, then the real ones."""
        left = list(wrong)

        def read(real):
            now = real()
            for ax, value in (left.pop(0) if left else {}).items():
                now[ax] = {**now[ax], "position": round(value * ps.ZR_PULSES_PER_UNIT)}
            return now
        self.fault("positions", read)
        return left

    def watch(self, seconds=0.0, ready=None):
        """Every position shown until ready() or for `seconds`: {axis: set of readings}, in the API and in the window."""
        seen, end = {ax: set() for ax in ps.ZR_AXES}, time.monotonic() + seconds

        def look():
            for ax in ps.ZR_AXES:
                seen[ax] |= {self.app._shown(ax), self.app.pos_var[ax].get()}
            return ready() if ready else time.monotonic() > end
        self.until(look)
        return seen

    def test_one_wrong_answer_is_thrown_away(self):
        start = self.status()
        for wrong in ({"r": 1.0}, {"r": 12.28}, {"z": -29.9}, {"z": 0.0, "r": 50}, {"z": 9, "r": 9}):
            # The first is R with the place of Z, nearer than the longest step.
            with self.subTest(wrong=wrong):
                n = len(self.app._inputs)
                left, sent = self.answers(wrong, wrong), []
                with mock.patch.object(self.app.api, "move_to", lambda *a: sent.append(a)):
                    self.until(lambda: len(left) == 1 and not all(self.app._read_ok.values()), 5)
                    refused = self.app._remote_step("axis/rel", {"axis": "X", "delta": 0.1}, self.app._stop_gen)
                    self.app._zr_step("R", 1.0, "REL")                       # a click in the window
                    seen = self.watch(0.8)
                self.assertIn("cannot be read", refused)
                self.assertEqual(sent, [])
                self.assertLessEqual(seen["Z"], {None, 1.0, "+1.0000", "+1.0000 ?"})
                self.assertLessEqual(seen["R"], {None, 0.0, "+0.0000", "+0.0000 ?"})
                now = self.status()
                self.assertEqual((now["z_run"], now["stops"], now["remote_axes"], now["ok"]),
                                 (start["z_run"], start["stops"], ["X", "Y", "Z", "R"], True))
                said = [e["text"] for e in list(self.app._inputs)[n:] if "[POSITION]" in e["text"]]
                self.assertEqual(len(said), 2 * len(wrong), said)
                self.assertIn("thrown away", said[-1])
                self.doCleanups()

    def test_wrong_in_another_way_every_time(self):
        start = self.status()["z_run"]
        self.answers({"z": 9}, {"z": 5}, {"z": 13}, {"z": 2}, {"z": 7})
        seen = self.watch(1.2)
        self.assertLessEqual(seen["Z"], {None, 1.0, "+1.0000", "+1.0000 ?"})
        self.assertEqual(self.status()["z_run"], start)

    def test_a_jump_that_lasts_counts(self):
        start = self.status()
        self.answers(*[{"z": 5.0}] * 50)
        self.watch(ready=lambda: self.app._shown("Z") == 5.0)
        now = self.status()
        self.assertNotEqual(now["z_run"], start["z_run"])
        self.assertEqual(now["remote_axes"], ["X", "Y"])
        self.assertTrue(any("Z jumped from +1.0000 to +5.0000" in e["text"] for e in self.app._inputs))

    def test_r_with_the_place_of_z_has_to_last_longer(self):
        start = self.status()["z_run"]
        self.answers(*[{"r": 1.0}] * 8)
        self.assertNotIn(1.0, self.watch(1.5)["R"])
        self.assertEqual(self.status()["z_run"], start)
        self.doCleanups()
        self.app.api.call("setZero", axis="z", value=0)                      # both at 0 after a restart: true after a while
        self.app.api.call("setZero", axis="r", value=0)
        self.until(lambda: (self.app._shown("Z"), self.app._shown("R")) == (0.0, 0.0), 6)

    def test_switch_clicked_during_a_restart(self):
        self.remote(False, "Z/R")
        self.app.remote["Z/R"].set(True)               # the click, then the restart, then what the click calls
        self.app._zr_restarted()
        self.app._on_remote("Z/R")
        self.wait(0.3)
        self.assertEqual(self.status()["remote_axes"], ["X", "Y"])
        self.assertFalse(self.app.remote["Z/R"].get())

    def test_slow_read_during_a_fast_jog(self):
        start = self.status()["z_run"]
        self.addCleanup(self.app._zr_set_motion, "Z", 0.1, 0.5, False)
        self.app._zr_set_motion("Z", 0.001, 0.5, False)

        def slow(real):
            time.sleep(1.5)
            return real()
        with mock.patch.dict(self.app.cfg["zr"]["Z"], jog_slow=0.001):
            self.app._key_jog_start(-1, 0.1, 0.5)
            self.wait(0.3)
            self.fault("positions", slow)
            self.wait(2)
            self.app._key_jog_stop()
        self.doCleanups()
        self.wait(1.6)
        self.assertLess(self.app._shown("Z"), 0.9)
        self.assertEqual(self.status()["z_run"], start)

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
        self.app._remote_step("axis/rel", {"axis": "Z", "delta": 0.01}, self.app._stop_gen)
        self.wait(1.5)
        self.assertLess(self.app._shown("Z"), 0.1)
        now = self.status()
        self.assertNotEqual(now.get("z_run"), start)
        self.assertEqual(now["remote_axes"], ["X", "Y"])
        self.assertFalse(self.app.remote["Z/R"].get())                       # the switch in the window too

        self.remote(True, "Z/R")
        self.app._on_api_event({"event": "reconnected", "axis": "z"})
        self.assertIn("being checked", self.step("Z", 0.01)[1]["error"])     # R is not at 0: it can be told
        self.until(lambda: self.status()["ok"], 3)
        self.assertEqual(self.status()["z_run"], now["z_run"])
        self.app._remote_zr_t = 0.0
        self.assertEqual(self.step("Z", 0.01)[0], 200)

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


class HomeAssistant(Window):
    """What goes to MQTT. No broker: the sender is replaced."""

    def setUp(self):
        self.sent = []
        sender = mock.Mock(publish=lambda state: self.sent.append((time.monotonic(), state)))
        for name, value in (("mqtt", sender), ("_mqtt_t", 0.0), ("_mqtt_sent", None)):
            patch = mock.patch.object(self.app, name, value)
            patch.start()
            self.addCleanup(patch.stop)

    def test_the_end_of_a_move_is_sent(self):
        for n in range(1, 9):                          # moves of 0.1 to 0.8 s: the end falls anywhere between two messages
            target = round(self.app._zr_pos("Z") + 0.05 * n, 4)
            self.app.api.move_to("z", target)
            self.until(lambda: self.app._shown("Z") == target)
            self.wait(0.5)
            self.assertEqual(self.sent[-1][1]["z_position"], target)
        gaps = [b[0] - a[0] for a, b in zip(self.sent, self.sent[1:])]
        self.assertGreaterEqual(min(gaps), ps.MQTT_GAP_S)

    def test_it_is_repeated_when_nothing_changes(self):
        with mock.patch.object(ps, "MQTT_REPEAT_S", 0.5):
            self.wait(2.5)
        self.assertIn(len(self.sent), (4, 5, 6))
        self.assertEqual(self.sent[0][1], self.sent[-1][1])

    def test_what_cannot_be_read_is_null(self):
        self.app.api.move_to("z", 1.0)
        self.until(lambda: self.app._shown("Z") == 1.0)
        self.wait(0.5)
        last = self.sent[-1][1]
        self.assertEqual((last["x_position"], last["z_position"], last["z_velocity"]), (0.0, 1.0, 0.1))

        self.fault("positions", lambda real: {**real(), "z": {"error": "no answer"}})
        self.wait(0.8)
        last = self.sent[-1][1]
        self.assertIsNone(last["z_position"])                                # not the old 1.0
        self.assertEqual((last["x_position"], last["r_position"]), (0.0, 0.0))
        self.assertEqual(json.loads(json.dumps(last)), self.app.api_state)   # the same in /api/status
        self.doCleanups()
        self.setUp()
        self.wait(0.8)
        self.assertEqual(self.sent[-1][1]["z_position"], 1.0)

        with mock.patch.dict(self.app.conn, X=False, Z=False):               # they did not answer at the start
            self.wait(0.5)
            last = self.sent[-1][1]
            self.assertEqual([last[k] for k in ("x_position", "z_position", "z_velocity", "z_acceleration")], [None] * 4)
            self.assertEqual((last["y_position"], last["r_velocity"]), (0.0, 0.5))


class LostLink(Window):
    """The bridge's real way to the Z/R controller, up to the vendor's DLL, which fake_mcc4.py replaces."""

    @classmethod
    def setUpClass(cls):
        cls.faults = tempfile.TemporaryDirectory()
        cls.zr = f"port = COM5\npython = {sys.executable}\npython_args = -B {os.path.join(ps.BASE_DIR, 'fake_mcc4.py')}"
        with mock.patch.dict(os.environ, MCC4_FAKE="1", FAKE_MCC4=cls.faults.name):
            super().setUpClass()

    @classmethod
    def tearDownClass(cls):
        super().tearDownClass()
        cls.faults.cleanup()

    def setUp(self):
        for fault in os.listdir(self.faults.name):
            if fault not in ("counters", "pid"):
                os.remove(os.path.join(self.faults.name, fault))
        self.until(lambda: all(self.app._read_ok.values()) and not self.app._lost, 20)
        self.app.api.move_to("z", 12.0)
        self.app.api.move_to("r", -29.9)
        self.until(lambda: (self.app._shown("Z"), self.app._shown("R")) == (12.0, -29.9))
        self.until(lambda: time.time() - float(self.app._z_run) > 1)
        self.remote(True, "Z/R")
        self.still()

    def cause(self, fault):
        """Ask the fake DLL for a fault, and wait until it has happened."""
        path = os.path.join(self.faults.name, fault)
        open(path, "w").close()
        self.until(lambda: not os.path.exists(path))

    def test_a_dll_that_hangs_comes_back_by_itself(self):
        self.cause("hang")
        start, refused = time.monotonic(), []

        def move():
            try:
                self.app.api.move_to("z", 5.0)
            except ps.StageError as e:
                refused.append(e)
        late = threading.Thread(target=move)
        late.start()
        self.until(lambda: self.app._shown("Z") is None)
        self.assertEqual(self.step("Z", 0.01)[0], 409)
        self.until(lambda: self.app._shown("Z") is not None, 20)
        self.assertLess(time.monotonic() - start, 15)
        late.join()
        self.assertTrue(refused)
        self.wait(0.5)
        self.assertEqual((self.app._shown("Z"), self.app._shown("R")), (12.0, -29.9))      # that move is not made late
        self.assertEqual(self.web("command/stop_all", {})[0], 200)                          # Stop reaches it again

    def lose(self, meanwhile=None):
        """The DLL hangs at rest; meanwhile() while Z/R is away. -> status before, statuses until all can be read again."""
        before, seen = self.status(), []
        self.cause("hang")
        self.until(lambda: self.app._shown("Z") is None)
        if meanwhile:
            meanwhile()
        self.until(lambda: seen.append(self.status()) or self.app._lost is None, 20)
        self.wait(0.3)
        return before, seen

    def test_remote_stays_on_when_all_is_as_before(self):
        self.remote(True)
        with mock.patch.object(ps, "ZR_SAME_READS", 15):                     # long enough to look at
            before = self.status()
            self.cause("hang")
            self.until(lambda: self.app._shown("Z") is None)
            for axis in "XZ":
                self.assertIn("cannot be read", self.app._remote_step("axis/rel", {"axis": axis, "delta": 0.01}, self.app._stop_gen))
            self.until(lambda: self.app._shown("Z") is not None, 20)
            self.assertFalse(self.status()["ok"])                            # a program that waits for ok waits for the check
            code, answer = self.step("Z", 0.01)
            self.assertEqual(code, 409)
            self.assertIn("being checked", answer["error"])
            self.until(lambda: self.status()["ok"], 10)
        after = self.status()
        for same in ("z_run", "stops", "remote_axes", "run"):
            self.assertEqual(after[same], before[same], same)
        self.assertTrue(self.app.remote["Z/R"].get())
        self.assertEqual(self.step("Z", -0.01)[0], 200)
        self.until(lambda: self.app._shown("Z") == 11.99)
        self.assertEqual(self.app._shown("R"), -29.9)

    def test_a_step_that_never_left_is_not_under_way(self):
        """In a release a step follows every half second: one of them nearly always waits behind the hang."""
        before = self.status()
        self.cause("hang")
        code, answer = self.step("Z", -0.01)
        self.assertEqual(code, 409)
        self.assertIn("not running", answer["error"])
        self.until(lambda: self.app._lost is None and self.app._shown("Z") is not None, 20)
        after = self.status()
        self.assertEqual((after["z_run"], after["remote_axes"], after["ok"]), (before["z_run"], before["remote_axes"], True))
        self.assertEqual(self.app._shown("Z"), 12.0)

    def test_a_wrong_answer_and_then_a_hang(self):
        """25 Dec 2026, 21:49: R with the place of Z, then no answer for more than 2 s."""
        left, before = [1, 1], self.status()

        def swapped(real):
            now = real()
            if left and "position" in now["r"]:
                left.pop()
                now["r"] = {**now["r"], "position": now["z"]["position"]}
            return now
        self.fault("positions", swapped)
        self.until(lambda: not left)
        self.lose()
        after = self.status()
        self.assertEqual((after["z_run"], after["remote_axes"], after["ok"]), (before["z_run"], before["remote_axes"], True))
        self.assertEqual(self.app._shown("R"), -29.9)

    def off(self, meanwhile, why):
        before, seen = self.lose(meanwhile)
        after = self.status()
        self.assertNotIn("Z", after["remote_axes"], (after["data"], [e["text"] for e in self.app._inputs][-8:]))
        self.assertNotEqual(after["z_run"], before["z_run"])
        self.assertFalse(self.app.remote["Z/R"].get())
        self.assertFalse([s for s in seen if s["ok"] and "Z" in s["remote_axes"]])
        self.assertTrue(any("Z/R was lost" in e["text"] and why in e["text"] for e in self.app._inputs), why)

    def test_off_when_it_reads_something_else(self):
        def counters(z):
            with open(os.path.join(self.faults.name, "counters"), "w") as f:
                json.dump([-29.9, z, 0.0, 0.0], f)
        counters(12.0002)                                      # the helper reads this only when it starts, so it cannot come too late
        self.off(None, "Z reads +12.0002 now instead of +12.0000")

    def test_off_when_the_counters_start_again(self):
        def restart():
            open(os.path.join(self.faults.name, "zero"), "w").close()
        self.lose(restart)
        self.until(lambda: self.app._shown("Z") == 0, 10)
        after = self.status()
        self.assertNotIn("Z", after["remote_axes"])
        self.assertTrue(any("jumped" in e["text"] or "Z/R was lost" in e["text"] for e in self.app._inputs))

    def test_off_when_somebody_pressed_stop_or_lock(self):
        self.off(lambda: self.web("command/stop_all", {}), "Stop, Lock or a release")

    def test_off_when_locked(self):
        def lock():
            self.app._toggle_lock()
            self.app._toggle_lock()
        self.off(lock, "Stop, Lock or a release")

    def test_off_when_it_was_away_too_long(self):
        with mock.patch.object(ps, "ZR_AWAY_MAX_S", 0.5):
            self.off(None, "for more than")

    def test_off_when_a_step_was_under_way(self):
        open(os.path.join(self.faults.name, "hang move"), "w").close()
        before = self.status()
        code, answer = self.step("Z", -0.01)
        self.assertRegex(answer["error"], "did not answer|may still move")
        self.until(lambda: any("with a move under way" in e["text"] for e in self.app._inputs), 20)
        self.until(lambda: self.app._lost is None, 20)
        after = self.status()
        self.assertNotIn("Z", after["remote_axes"])
        self.assertNotEqual(after["z_run"], before["z_run"])


def freeze(pid, on=True):
    """The whole process stands still, as when it hangs."""
    import ctypes
    ntdll, kernel = ctypes.WinDLL("ntdll"), ctypes.WinDLL("kernel32")
    kernel.OpenProcess.restype = ctypes.c_void_p
    handle = ctypes.c_void_p(kernel.OpenProcess(0x0800, False, pid))
    (ntdll.NtSuspendProcess if on else ntdll.NtResumeProcess)(handle)
    kernel.CloseHandle(handle)


@unittest.skipUnless(os.name == "nt", "Windows")
class LinkComesBack(LostLink):
    """29 Dec 2026: three times the link program hung, and only a new start of the window brought it back."""
    ports = "SIM"

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.app.auto_zero()
        cls.until(cls("setUp"), lambda: not cls.app._auto_zeroing.is_set() and all(cls.app._xy_known.values()), 120)
        cls.app.api.move_by("x", 1.0)

    def setUp(self):
        with mock.patch.dict(os.environ, MCC4_FAKE="1", FAKE_MCC4=self.faults.name):
            super().setUp()
        env = mock.patch.dict(os.environ, MCC4_FAKE="1", FAKE_MCC4=self.faults.name)
        env.start()
        self.addCleanup(env.stop)
        self.app._api_next = 0.0
        self.remote(True)

    def comes_back(self, seconds=60):
        """-> the status after it"""
        old = self.app.api
        self.until(lambda: self.app.api is not old, seconds)
        self.until(lambda: self.status()["ok"], 30)
        self.assertIsNotNone(old._proc.poll())
        self.wait(0.5)
        return self.status()

    def as_before(self, before, after):
        for same in ("z_run", "stops", "remote_axes", "run", "unknown"):
            self.assertEqual(after[same], before[same], same)
        for ax in "XYZR":
            self.assertAlmostEqual(after["data"][f"{ax}_position"], before["data"][f"{ax}_position"], 4)
        answer = self.step("X", 0.1)
        self.assertEqual(answer[0], 200, (answer, [e["text"] for e in self.app._inputs][-12:]))
        self.still()
        self.assertEqual(self.step("Z", -0.01)[0], 200)
        self.until(lambda: self.app._shown("Z") == 11.99)

    def test_ended(self):
        before, asked, real = self.status(), [], ps.StageApi.open
        with mock.patch.object(ps.StageApi, "open", lambda api, axes, **more: asked.append((axes, more)) or real(api, axes, **more)):
            self.app.api._proc.kill()
            after = self.comes_back()
        (axes, more), = asked                                   # a lane may have been under way: X and Y stand before anything else is done
        self.assertEqual([axes["x"]["stopFirst"], axes["y"]["stopFirst"], more["mcc4"]["stopFirst"]], [True] * 3)
        self.as_before(before, after)
        self.assertEqual(before["remote_axes"], ["X", "Y", "Z", "R"])
        self.assertEqual({a["level"] for a in self.app._applied.values()}, {next(iter(self.app._applied.values()))["level"]})
        self.assertTrue(any("has ended: it is ended and started again" in e["text"] for e in self.app._inputs), [e["text"] for e in self.app._inputs][-12:])

    def test_hangs(self):
        """The link program and the helper behind it both stand still: neither notices that anything has ended."""
        before, api = self.status(), self.app.api
        self.assertTrue(api._helper)
        import ctypes
        kernel = ctypes.WinDLL("kernel32")
        kernel.GetProcessId.argtypes = (ctypes.c_void_p,)
        helper = ctypes.c_void_p(kernel.OpenProcess(0x0400 | 0x1, False, self.helper_pid()))
        freeze(self.helper_pid())
        freeze(api._proc.pid)
        begun = time.monotonic()
        after = self.comes_back()
        self.assertLess(time.monotonic() - begun, 30)
        code = ctypes.c_uint32()
        kernel.GetExitCodeProcess(helper, ctypes.byref(code))
        kernel.CloseHandle(helper)
        self.assertNotEqual(code.value, 259)                    # the old helper is gone too: it would keep the port
        self.as_before(before, after)

    def helper_pid(self):
        with open(os.path.join(self.faults.name, "pid")) as f:
            return int(f.read())

    def test_one_axis_stays_away(self):
        real = ps.StageApi.positions
        away = self.app.api
        self.fault("positions", lambda _: {**real(away), "r": {"error": "The controller: no answer in 2200 ms"}, "z": {"error": "The controller: no answer in 2200 ms"}})
        with mock.patch.object(ps, "API_STUCK_S", 2.0):
            self.until(lambda: self.app._shown("Z") is None)
            self.assertIsNotNone(self.app._shown("X"))          # the others are still shown
            before = self.status()
            after = self.comes_back()
        self.assertEqual((after["z_run"], after["remote_axes"]), (before["z_run"], before["remote_axes"]))
        self.assertEqual(self.app._shown("Z"), 12.0)
        self.assertTrue(any("has not read Z and R for" in e["text"] for e in self.app._inputs))

    def test_somebody_moved_z_meanwhile(self):
        def moved(real):
            with open(os.path.join(self.faults.name, "counters"), "w") as f:
                json.dump([-29.9, 11.5, 0.0, 0.0], f)
            real()
        self.fault("kill", moved)
        before = self.status()
        self.app.api._proc.kill()
        after = self.comes_back()
        self.assertEqual(after["remote_axes"], ["X", "Y"])       # Remote Z/R is off
        self.assertNotEqual(after["z_run"], before["z_run"])

    # of LostLink, not again
    test_a_dll_that_hangs_comes_back_by_itself = test_remote_stays_on_when_all_is_as_before = test_a_step_that_never_left_is_not_under_way = None
    test_a_wrong_answer_and_then_a_hang = test_off_when_it_reads_something_else = test_off_when_the_counters_start_again = None
    test_off_when_somebody_pressed_stop_or_lock = test_off_when_locked = test_off_when_it_was_away_too_long = test_off_when_a_step_was_under_way = None


class OneWindow(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.dir.cleanup)
        self.path = os.path.join(self.dir.name, "lock")

    def test_a_second_window_is_refused(self):
        first = ps.only_window(self.path)
        begun = time.monotonic()
        self.assertIn("open already", ps.only_window(self.path))
        self.assertLess(time.monotonic() - begun, 1)
        first.close()
        ps.only_window(self.path).close()                       # also if the last one has crashed and said nothing

    def test_one_that_is_closing_is_waited_for(self):
        first = ps.only_window(self.path)
        ps.window_says(first, "closing")
        self.assertIn("still closing", ps.only_window(self.path, 0.5))
        threading.Timer(0.6, first.close).start()
        ps.only_window(self.path, 10).close()


class PortTaken(Window):
    @classmethod
    def setUpClass(cls):
        with mock.patch.object(ps, "PORT_RETRY_S", 0.3):
            super().setUpClass()

    @classmethod
    def port_chosen(cls):                      # an old stage window still has it
        cls.other = socket.socket()
        cls.other.bind(("0.0.0.0", cls.port))
        cls.other.listen()

    def test_it_is_tried_again(self):
        self.until(lambda: any("is taken by another program" in e["text"] for e in self.app._inputs), 10)
        self.other.close()
        self.until(lambda: any("is free now" in e["text"] for e in self.app._inputs), 10)
        self.assertEqual(self.web("status")[0], 200)


if __name__ == "__main__":
    unittest.main()
