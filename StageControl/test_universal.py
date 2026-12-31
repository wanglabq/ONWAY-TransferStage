"""The window moves its motors through universal-control only, and other programs move them through the same: the Station and the Stage there, over this very window. On the link program's simulated controllers. No hardware.

  python StageControl/test_universal.py      needs what test_remote.py needs, and universal-control
"""
import os
import re
import threading
import time
import unittest

import test_remote
from test_remote import ps
import stage_api
import station_control
from station_control import open_stage, open_station
from station_control.motors import pearl

HERE = os.path.dirname(os.path.abspath(__file__))


class OneWay(unittest.TestCase):
    def test_the_motors_are_those_of_universal_control(self):
        self.assertIs(stage_api, pearl)
        self.assertTrue(issubclass(ps.MovesNotedApi, pearl.StageApi))

    def test_nothing_here_speaks_to_a_controller(self):
        for name in ("PearlStage.py", "stage_api.py", "ui_theme.py"):
            with open(os.path.join(HERE, name), encoding="utf-8") as f:
                self.assertEqual(re.findall(r"^\s*(?:import|from) (?:serial|clr|subprocess|ctypes|usb)\b.*|WinDLL|\bPopen\(", f.read(), re.M), [], name)

    def test_without_universal_control(self):
        old = os.environ.get("UNIVERSAL_CONTROL")
        self.addCleanup(lambda: os.environ.pop("UNIVERSAL_CONTROL", None) if old is None else os.environ.update(UNIVERSAL_CONTROL=old))
        os.environ["UNIVERSAL_CONTROL"] = HERE
        with open(os.path.join(HERE, "stage_api.py"), encoding="utf-8") as f, self.assertRaisesRegex(ImportError, "universal-control, and that is not on this PC"):
            exec(compile(f.read(), "stage_api.py", "exec"), {"__file__": os.path.join(HERE, "stage_api.py"), "__name__": "again"})

    def test_the_travel_of_the_model_holds(self):
        asked = {"axes": {"z": {"index": 1, "pulsesPerUnit": 10000, "limits": [-10000, 180000]}, "r": {"index": 0, "pulsesPerUnit": 10000, "limits": [-3600000, 3600000]}}}
        given, text = pearl._inside_travel(asked)
        self.assertEqual((given["axes"]["z"]["limits"], given["axes"]["r"]["limits"]), ([0, 170000], [-3600000, 3600000]))
        self.assertIn("Z -1 to 18, but its travel is 0 to 17", text)
        self.assertEqual(asked["axes"]["z"]["limits"], [-10000, 180000])
        self.assertEqual(pearl._inside_travel(None), (None, ""))


class Through(test_remote.Window):
    """Program -> Stage of universal-control -> this window -> motors of universal-control -> simulated controllers."""

    def there(self, call):
        """call() in a thread of its own, while the window runs. -> what it gives"""
        out = []

        def run():
            try:
                out.append((call(), None))
            except Exception as e:
                out.append((None, e))
        t = threading.Thread(target=run)
        t.start()
        self.until(lambda: not t.is_alive())
        if out[0][1]:
            raise out[0][1]
        return out[0][0]

    def setUp(self):
        self.folder = test_remote.tempfile.TemporaryDirectory()
        self.addCleanup(self.folder.cleanup)
        for pair in ("X/Y", "Z/R"):
            self.remote(True, pair)
        if not all(self.app._xy_known.values()):
            self.app.auto_zero()
            self.until(lambda: not self.app._auto_zeroing.is_set() and all(self.app._xy_known.values()))
        self.still()
        self.more = {"motors": f"http://127.0.0.1:{self.port}/api/v1", "ways": {("sample_xy", "x"): 1, ("sample_xy", "y"): -1, ("sample_r", ""): 1}, "folder": self.folder.name}

    def test_a_program_moves_each_axis(self):
        station = open_station("pearl", **self.more)

        def run():
            with station.control("test"):
                before = station.read()
                for unit, by in ((station.sample_xy, {"x": 0.05}), (station.sample_xy, {"y": 0.04}), (station.sample_r, 0.5), (station.stamp_z, 0.02)):
                    unit.move_by(by)
                    unit.wait()
                return before, station.read()
        a, b = self.there(run)
        self.assertAlmostEqual(b["sample_xy"].place["x"] - a["sample_xy"].place["x"], 0.05, 3)
        self.assertAlmostEqual(b["sample_xy"].place["y"] - a["sample_xy"].place["y"], 0.04, 3)
        self.assertAlmostEqual(b["sample_r"].place - a["sample_r"].place, 0.5, 3)
        self.assertAlmostEqual(b["stamp_z"].place - a["stamp_z"].place, 0.02, 3)

    def test_the_stamp_down_only_with_pictures_and_stop_holds(self):
        stage = open_stage("pearl", **self.more)

        def run():
            with stage.control("test"):
                up = stage.stamp_z.guarded_move(1.0, 1.0)
                while up.confirm():
                    time.sleep(0.05)
                stage.stamp_z.keep(lowest=0.5)
                with self.assertRaises(station_control.Refused):
                    stage.stamp_z.guarded_move(0.8, 0.05)                            # without a picture
                down = stage.stamp_z.guarded_move(0.6, 0.05, picture=time.time())
                for _ in range(5):
                    time.sleep(0.1)
                    self.assertTrue(down.confirm(time.time()))
                stage.stop("the test")
                with self.assertRaises(station_control.Stopped):
                    stage.stamp_z.move_by(0.01)
                stage.reset("the test", contact_gone=True)
                return up.ended, stage.read()["stamp_z"]
        ended, z = self.there(run)
        self.assertEqual((ended, z.moving), ("arrived", False))
        self.assertTrue(0.6 < z.place < 1.0, z)


if __name__ == "__main__":
    unittest.main()
