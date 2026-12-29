"""
Python client for the Wang Lab Universal Control API (Node.js package
wanglabq/onway-3-axis-long-range), through its stage bridge (bin/stage-bridge.js):
SRC-101A axes (X/Y) and the Onway MCC-4 controller (Transfer Pearl Z/R).

The bridge is a Node process that owns the serial ports and drives them only
through Src101aController and UniversalAxis. This module starts it, sends one
JSON request per line and waits for the matching reply. Calls are thread-safe
and may overlap; stop() is answered even while a move or Auto Zero is queued.
"""
import collections
import ctypes
import itertools
import json
import os
import shutil
import subprocess
import threading


if os.name == "nt":
    kernel = ctypes.WinDLL("kernel32")         # of its own: the types below are nobody else's business
    kernel.OpenProcess.restype, kernel.OpenProcess.argtypes = ctypes.c_void_p, (ctypes.c_uint32, ctypes.c_int, ctypes.c_uint32)
    kernel.TerminateProcess.argtypes, kernel.CloseHandle.argtypes = (ctypes.c_void_p, ctypes.c_uint32), (ctypes.c_void_p,)


class StageError(Exception):
    """The API refused a request or did not answer."""


def find_node(configured: str = "") -> str:
    """Node.js executable: the configured path, else `node` on PATH."""
    if configured:
        if os.path.isfile(configured):
            return configured
        raise StageError(f"Node.js not found at {configured} (config.ini [Api] node)")
    found = shutil.which("node")
    if not found:
        raise StageError("Node.js not found. Install it (winget install OpenJS.NodeJS.LTS) "
                         "or set [Api] node in config.ini")
    return found


class StageApi:
    def __init__(self, node: str, bridge: str, on_event=None):
        if not os.path.isfile(bridge):
            raise StageError(f"Stage API bridge not found: {bridge} (config.ini [Api] api_dir)")
        self._on_event = on_event
        self._ids = itertools.count(1)
        self._pending = {}
        self._lock = threading.Lock()
        self._stderr = collections.deque(maxlen=20)
        self._helper = None                    # Windows' handle of the MCC-4 helper, see kill
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "ABOVE_NORMAL_PRIORITY_CLASS", 0)       # a busy PC must not hold up a Stop
        self._proc = subprocess.Popen(
            [node, bridge],
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            text=True, encoding="utf-8", bufsize=1, creationflags=flags,
            cwd=os.path.dirname(os.path.dirname(os.path.abspath(bridge))),
        )
        threading.Thread(target=self._read_stdout, daemon=True).start()
        threading.Thread(target=self._read_stderr, daemon=True).start()

    # ---- plumbing ----
    def _read_stdout(self):
        for line in self._proc.stdout:
            try:
                msg = json.loads(line)
            except ValueError:
                continue
            if msg.get("event") == "helper":
                self._hold_helper(msg["pid"])
                continue
            if "event" in msg:
                if self._on_event:
                    try:
                        self._on_event(msg)
                    except Exception:
                        pass
                continue
            with self._lock:
                slot = self._pending.pop(msg.get("id"), None)
            if slot:
                slot["reply"] = msg
                slot["done"].set()
        # The bridge exited: fail everything still waiting.
        with self._lock:
            pending, self._pending = self._pending, {}
        for slot in pending.values():
            slot["reply"] = {"ok": False, "error": self._exit_reason()}
            slot["done"].set()

    def _read_stderr(self):
        for line in self._proc.stderr:
            self._stderr.append(line.rstrip())

    def _exit_reason(self) -> str:
        tail = " / ".join(list(self._stderr)[-3:])
        return "Stage API stopped" + (f": {tail}" if tail else "")

    @property
    def alive(self) -> bool:
        return self._proc.poll() is None

    def call(self, cmd: str, timeout: float = 5.0, **args):
        if not self.alive:
            raise StageError(self._exit_reason())
        rid = next(self._ids)
        slot = {"done": threading.Event(), "reply": None}
        with self._lock:
            self._pending[rid] = slot
            try:
                self._proc.stdin.write(json.dumps({"id": rid, "cmd": cmd, **args}) + "\n")
                self._proc.stdin.flush()
            except OSError:
                self._pending.pop(rid, None)
                raise StageError(self._exit_reason())
        if not slot["done"].wait(timeout):
            with self._lock:
                self._pending.pop(rid, None)
            raise StageError(f"No reply to {cmd} from the stage API in {timeout:.0f} s")
        reply = slot["reply"]
        if not reply.get("ok"):
            raise StageError(reply.get("error", "unknown error"))
        return reply.get("result")

    # ---- API ----
    def open(self, axes: dict, max_level: int = 48, pps_per_level: float = 1000, mcc4: dict = None):
        """axes: SRC-101A axes. mcc4: {port, dll, python, pythonArgs, axes: {z: {index, limits}}}."""
        extra = {"mcc4": mcc4} if mcc4 else {}
        return self.call("open", timeout=30, axes=axes, maxLevel=max_level, ppsPerLevel=pps_per_level, **extra)

    def positions(self) -> dict:
        return self.call("positions", timeout=3)

    def move_to(self, axis: str, mm: float):
        return self.call("moveTo", axis=axis, mm=mm)

    def move_by(self, axis: str, mm: float):
        return self.call("moveBy", axis=axis, mm=mm)

    def hold(self, axis: str, direction: int, pulses: int):
        return self.call("hold", axis=axis, direction=direction, pulses=pulses)

    def go(self, axis: str, mm: float, alive_s: float, mm_per_sec: float = None):
        """One move that goes on only while heard() comes at least every alive_s. mm_per_sec: Z or R, for this move only."""
        return self.call("go", axis=axis, mm=mm, aliveMs=round(alive_s * 1000), mmPerSec=mm_per_sec)

    def heard(self, axes: list) -> dict:
        return self.call("alive", timeout=2, axes=axes)

    def halt(self, axes: list):
        """Ends a go() at once. No Stop: nothing else is cancelled."""
        return self.call("halt", timeout=3, axes=axes)

    def stop(self, axis: str = None):
        return self.call("stop", timeout=3, **({"axis": axis} if axis else {}))

    def speed(self, axis: str, level: int):
        return self.call("speed", axis=axis, level=level)

    def speed_mm(self, axis: str, mm_per_sec: float):
        """Closest calibrated level -> {level, pps, mmPerSec} (the real speed)."""
        return self.call("speedMm", axis=axis, mmPerSec=mm_per_sec)

    def speed_range(self, axis: str):
        """Calibrated speeds -> {min, max, speeds: [{level, mmPerSec}]} in mm/s."""
        return self.call("speedRange", axis=axis)

    def auto_zero(self, axis: str, minus_end_pulses=None, margin: int = 50_000, level: int = 24,
                  levels: list = None, timeout: float = 900):
        """levels: go from end to end and back at each of them -> also {forth, back: {level: counts}, extra}; no limits are set then."""
        args = {"axis": axis, "margin": margin, **({"levels": levels} if levels else {"level": level})}
        if minus_end_pulses is not None:
            args["minusEndPulses"] = minus_end_pulses
        return self.call("autoZero", timeout=timeout, **args)

    # ---- MCC-4 axes (Z, R) ----
    def motion(self, axis: str) -> dict:
        """Speed and acceleration parameters -> {speed, accel} (units/s, units/s^2)."""
        return self.call("motion", axis=axis)

    def set_motion(self, axis: str, speed: float = None, accel: float = None) -> dict:
        return self.call("setMotion", axis=axis, speed=speed, accel=accel)

    def configure(self, axis: str, limits, levels: dict = None):
        """levels: {level: {scale, speed, back}} takes the place of the calibration given to open()."""
        return self.call("configure", axis=axis, limits=list(limits) if limits else None, **({"levels": levels} if levels else {}))

    def close(self):
        try:
            if self.alive:
                self.call("close", timeout=3)
        except StageError:
            pass
        try:
            self._proc.wait(3)
        except subprocess.TimeoutExpired:
            pass
        self.kill()

    def _hold_helper(self, pid):
        """Keep hold of the process itself: its number may belong to another program later."""
        if os.name == "nt":
            old, self._helper = self._helper, kernel.OpenProcess(1, False, pid)          # 1: may be ended
            if old:
                kernel.CloseHandle(old)

    def kill(self):
        """End the bridge and its MCC-4 helper, also if both hang: a helper that stays would keep the COM port. They stop no axis then."""
        if self.alive:
            self._proc.kill()
        if self._helper:                       # one that hangs does not notice that the bridge is gone
            kernel.TerminateProcess(self._helper, 1)
            kernel.CloseHandle(self._helper)
            self._helper = None
        try:
            self._proc.wait(5)
            self._proc.stdin.close()
        except (subprocess.TimeoutExpired, OSError):
            pass
