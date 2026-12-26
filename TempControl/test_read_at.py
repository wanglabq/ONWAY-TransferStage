"""When was the temperature read? No hardware: the reading loop alone, with a made-up controller.

  python TempControl/test_read_at.py

The program itself is not imported: that needs its packages and reads TempConfig.ini.
"""
import ast
import os
import types
import unittest

PROGRAM = os.path.join(os.path.dirname(os.path.abspath(__file__)), "TempControl_MQTT_LongHistory.py")
NAMES = {"update_modbus_values_loop", "data_store", "last_param_values", "stop_threads"}


def run(*temperatures):
    """The program's loop, one turn per temperature, at 1000, 1001, ... seconds. An exception ends it, as a pulled cable does. -> what /api/data gives"""
    left, clock = list(temperatures), [1000.0]

    class App:
        running = property(lambda self: bool(left))
        data_save_var = types.SimpleNamespace(get=lambda: False)

    def read(client, address):
        if address != 18504:
            return 1.0
        if isinstance(left[0], Exception):
            raise left.pop(0)
        return left.pop(0)

    with open(PROGRAM, encoding="utf-8") as f:
        tree = ast.parse(f.read())
    parts = [node for node in tree.body if getattr(node, "name", None) in NAMES
             or isinstance(node, ast.Assign) and getattr(node.targets[0], "id", None) in NAMES]
    turn = types.SimpleNamespace(time=lambda: clock[0], sleep=lambda s: clock.__setitem__(0, clock[0] + 1))
    program = dict(time=turn, client=None, read_register=read, print=lambda *a: None)
    exec(compile(ast.Module(parts, []), PROGRAM, "exec"), program)
    program["update_modbus_values_loop"](App())
    return program["data_store"]


class ReadAt(unittest.TestCase):
    def test_time_of_the_last_real_reading(self):
        data = run(80.0, 81.0)
        self.assertEqual((data["Temperature"], data["ReadAt"]), (81.0, 1001))

    def test_no_answer_is_no_reading(self):
        self.assertIsNone(run(None)["ReadAt"])
        data = run(80.0, None, None, None)
        self.assertEqual((data["Temperature"], data["ReadAt"]), (None, 1000))

    def test_when_the_loop_has_ended_the_old_value_can_be_told(self):
        data = run(80.0, 81.0, OSError("cable"), 82.0)
        self.assertEqual((data["Temperature"], data["ReadAt"]), (81.0, 1001))       # the old value is still given out


if __name__ == "__main__":
    unittest.main()
