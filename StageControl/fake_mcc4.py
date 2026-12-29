"""Stands in for the Z/R controller in test_remote.py: the bridge's own helper, with a made-up MCC4DLL.

The bridge starts it as [ZR] python + python_args. The counters live in a file, as the real ones live in
the controller, so they outlast a helper that is ended and started again. Faults are asked for by files in
the folder FAKE_MCC4: "hang" (the next reading never returns), "hang move" (the next move does not), "zero" (the counters restart at 0).
"""
import importlib.util
import json
import os
import sys
import time

FOLDER = os.environ["FAKE_MCC4"]


def asked(name):
    try:
        os.remove(os.path.join(FOLDER, name))
        return True
    except OSError:
        return False


spec = importlib.util.spec_from_file_location("mcc4_helper", sys.argv[-1])
helper = importlib.util.module_from_spec(spec)
spec.loader.exec_module(helper)


class Controller(helper._FakeSp):
    def __init__(self):
        super().__init__()
        with open(os.path.join(FOLDER, "pid"), "w") as f:        # for a test that lets this process hang
            f.write(str(os.getpid()))
        try:
            with open(os.path.join(FOLDER, "counters")) as f:
                self.pos = json.load(f)
        except OSError:
            pass

    def _keep(self):
        with open(os.path.join(FOLDER, "counters"), "w") as f:
            json.dump(self.pos, f)

    def MoCtrCard_GetAxisPos(self, ax, buf):
        if asked("hang"):
            time.sleep(60)
        if asked("zero"):
            self.pos = [0.0] * 4
            self._keep()
        return super().MoCtrCard_GetAxisPos(ax, buf)

    def MoCtrCard_MCrlAxisAbsMove(self, ax, value):
        if asked("hang move"):
            time.sleep(60)
        result = super().MoCtrCard_MCrlAxisAbsMove(ax, value)
        self._keep()
        return result


helper._FakeSp = Controller
helper.main()
