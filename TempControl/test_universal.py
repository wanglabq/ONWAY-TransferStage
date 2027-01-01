"""The temperature window reaches its heater through universal-control only. No hardware: a made-up serial line.

  python TempControl/test_universal.py       needs universal-control beside this repository, or UNIVERSAL_CONTROL

The program itself is not started: that needs its packages and reads TempConfig.ini.
"""
import ast, os, re, sys, types, unittest
from unittest import mock

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import heater_api
from station_control.heaters import otc9600

PROGRAM = os.path.join(HERE, "TempControl_MQTT_LongHistory.py")


def program():
    with open(PROGRAM, encoding="utf-8") as f:
        return f.read()


class OneWay(unittest.TestCase):
    def test_the_heater_is_that_of_universal_control(self):
        self.assertIs(heater_api, otc9600)

    def test_nothing_here_speaks_to_a_controller(self):
        self.assertEqual(re.findall(r"^\s*(?:import|from) (?:serial|pymodbus)\b.*|ModbusClient|read_holding_registers", program(), re.M), [])

    def test_all_that_the_window_uses_is_there(self):
        used = {n.attr for n in ast.walk(ast.parse(program())) if isinstance(n, ast.Attribute) and isinstance(n.value, ast.Name) and n.value.id == "heater_api"}
        self.assertEqual(used, {"connect"})
        for name in used | {"read_register", "write_register"}:
            self.assertTrue(callable(getattr(heater_api, name)))

    def test_connect_as_the_window_does(self):
        """Its own method, with the line of pymodbus made up: once it opens, once it does not."""
        made = []

        def line(**said):
            made.append(said)
            return types.SimpleNamespace(connect=lambda: said["port"] == "COM4")
        method = next(n for n in ast.walk(ast.parse(program())) if isinstance(n, ast.FunctionDef) and n.name == "_connect_modbus")
        space = {"heater_api": heater_api, "SERIAL_OPTS": dict(baudrate=9600, parity="N", stopbits=1, bytesize=8), "client": None, "stop_threads": True}
        exec(compile(ast.Module([method], []), PROGRAM, "exec"), space)
        package, part = types.ModuleType("pymodbus"), types.ModuleType("pymodbus.client")
        part.ModbusSerialClient = line
        with mock.patch.dict(sys.modules, {"pymodbus": package, "pymodbus.client": part}):
            self.assertFalse(space["_connect_modbus"](None, "COM9"))
            self.assertIsNone(space["client"])
            self.assertTrue(space["_connect_modbus"](None, "COM4"))
        self.assertIsNotNone(space["client"])
        self.assertFalse(space["stop_threads"])
        self.assertEqual(made[1], dict(port="COM4", baudrate=9600, parity="N", stopbits=1, bytesize=8, timeout=3))

    def test_without_universal_control(self):
        with open(os.path.join(HERE, "heater_api.py"), encoding="utf-8") as f, mock.patch.dict(os.environ, {"UNIVERSAL_CONTROL": HERE}), self.assertRaisesRegex(ImportError, "universal-control, and that is not on this PC"):
            exec(compile(f.read(), "heater_api.py", "exec"), {"__file__": os.path.join(HERE, "heater_api.py"), "__name__": "again"})


if __name__ == "__main__":
    unittest.main()
