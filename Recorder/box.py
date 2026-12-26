"""
Uploads recordings to Box while the recorder window is open.

A person signs in on Box's own page in a private browser window. The sign-in is
kept in the memory of rclone (https://rclone.org) only: nothing is written to
this PC, and it is gone when the window closes, also after a crash. This
program never sees a password.

Recordings are written to "Save in" first and uploaded from there, so a slow or
lost connection costs no picture. Nothing is ever deleted or replaced on Box,
except the pages in "Stacks", which grow (Box keeps their older versions).
"""
import base64
import ctypes
import json
import os
import re
import secrets
import subprocess
import threading
import time
import urllib.error
import urllib.request
import webbrowser
from ctypes import wintypes

HERE = os.path.dirname(os.path.abspath(__file__))
FOLDER = "Wang Lab AI/auto2Dtransfer"        # on Box
STACKS = "Stacks"                            # the stack records of the pickup program, beside the recordings
SIGN_IN_S = 300
EVERY_S, STACKS_S = 20, 600
LEFT_ALONE_S = 12 * 3600                     # a recording that was never stopped is uploaded after this time
EDGE = tuple(os.path.join(os.environ.get(p, ""), "Microsoft", "Edge", "Application", "msedge.exe")
             for p in ("ProgramFiles(x86)", "ProgramFiles"))
QUIET = 0x08000000 | 0x00004000              # no console window, below normal priority: the live view comes first

_open = urllib.request.build_opener(urllib.request.ProxyHandler({})).open


class BoxError(Exception):
    pass


def open_private(url):
    """In a private window, or the next person at this PC would still be signed in to Box in the browser."""
    edge = next((e for e in EDGE if os.path.isfile(e)), None)
    if edge:
        subprocess.Popen([edge, "--inprivate", "--new-window", url])
    else:
        webbrowser.open(url)


class _Job:
    """Windows ends the programs in it when this one ends, however that happens."""

    def __init__(self):
        k = self.k = ctypes.WinDLL("kernel32", use_last_error=True)
        k.CreateJobObjectW.restype = wintypes.HANDLE
        k.CreateJobObjectW.argtypes = (ctypes.c_void_p, wintypes.LPCWSTR)
        k.SetInformationJobObject.argtypes = (wintypes.HANDLE, ctypes.c_int, ctypes.c_void_p, wintypes.DWORD)
        k.AssignProcessToJobObject.argtypes = (wintypes.HANDLE, wintypes.HANDLE)

        class Limits(ctypes.Structure):      # JOBOBJECT_EXTENDED_LIMIT_INFORMATION
            _fields_ = [("times", ctypes.c_int64 * 2), ("flags", wintypes.DWORD), ("sizes", ctypes.c_size_t * 2),
                        ("processes", wintypes.DWORD), ("affinity", ctypes.c_size_t), ("classes", wintypes.DWORD * 2),
                        ("io", ctypes.c_uint64 * 6), ("memory", ctypes.c_size_t * 4)]
        limits = Limits(flags=0x2000)        # KILL_ON_JOB_CLOSE
        self.handle = k.CreateJobObjectW(None, None)
        if not self.handle or not k.SetInformationJobObject(self.handle, 9, ctypes.byref(limits), ctypes.sizeof(limits)):
            raise BoxError("Windows could not protect the sign-in")

    def add(self, process):
        if not self.k.AssignProcessToJobObject(self.handle, int(process._handle)):
            process.kill()
            raise BoxError("Windows could not protect the sign-in")


class Rclone:
    """rclone with its settings in memory only (--config "")."""

    def __init__(self, exe):
        self.exe, self.job, self.process, self.asking, self.closed = exe, _Job(), None, None, False

    def _run(self, args, env=None, out=subprocess.DEVNULL):
        p = subprocess.Popen([self.exe, *args, "--config", ""], env={**os.environ, **(env or {})}, stdin=subprocess.DEVNULL,
                             stdout=out, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="replace", creationflags=QUIET)
        self.job.add(p)
        if self.closed:
            p.kill()
        return p

    @staticmethod
    def _wait_for(process, pattern):
        """The first match in what it reports. The rest is read and thrown away, or it would stand still."""
        for line in process.stderr:
            found = re.search(pattern, line)
            if found:
                threading.Thread(target=process.stderr.read, daemon=True).start()
                return found[0]
        raise BoxError("rclone ended at once")

    def ask(self, show=open_private):
        """Box's page. -> the sign-in; it goes nowhere but into start()."""
        p = self.asking = self._run(["authorize", "box", "--auth-no-open-browser"], out=subprocess.PIPE)
        timer = threading.Timer(SIGN_IN_S, p.kill)
        timer.daemon = True
        timer.start()
        try:
            show(self._wait_for(p, r"http://127\.0\.0\.1:\d+/auth\?\S+"))
            found = re.search(r"\{.*\}", p.stdout.read(), re.S)
        finally:
            timer.cancel()
            p.kill()
        if not found:
            raise BoxError("Not signed in")
        return found[0]

    def start(self, token=None):
        key = secrets.token_urlsafe(24)
        self._auth = "Basic " + base64.b64encode(f"recorder:{key}".encode()).decode()
        self.process = self._run(["rcd", "--rc-addr", "127.0.0.1:0", "--tpslimit", "10", "--transfers", "2", "--checkers", "2"],
                                 {"RCLONE_RC_USER": "recorder", "RCLONE_RC_PASS": key})
        self.url = self._wait_for(self.process, r"http://127\.0\.0\.1:\d+/")
        if token:
            self.call("config/create", name="box", type="box", parameters={"token": token}, opt={"nonInteractive": True})

    def call(self, command, **values):
        request = urllib.request.Request(self.url + command, json.dumps(values).encode(),
                                         {"Content-Type": "application/json", "Authorization": self._auth})
        try:
            with _open(request, timeout=60) as reply:
                return json.loads(reply.read())
        except urllib.error.HTTPError as e:
            raise BoxError(json.loads(e.read()).get("error", str(e))) from None

    def run(self, command, **values):
        """A command that may take long."""
        job = self.call(command, _async=True, **values)["jobid"]
        while True:
            if self.closed:
                raise BoxError("Signed out")
            state = self.call("job/status", jobid=job)
            if state["finished"]:
                if not state["success"]:
                    raise BoxError(state["error"])
                return state.get("output") or {}
            time.sleep(0.2)

    def close(self):
        self.closed = True
        for p in (self.asking, self.process):
            if p and p.poll() is None:
                p.kill()


class Uploader:
    """state: off, signing in, on. text and problem: for the window. folder and recording are set by the window."""

    def __init__(self, exe, done_file, folder=FOLDER, make=Rclone):
        self.exe, self.done_file, self.make = exe, done_file, make
        self.target = "box:" + folder.strip("/")
        self.state, self.text, self.problem, self.left = "off", "Not signed in: recordings are not uploaded", False, 0
        self.folder, self.recording = "", None
        self._rclone, self._wake, self._stacks_at = None, threading.Event(), float("-inf")

    # ---- sign in and out ----
    def sign_in(self):
        if self.state != "off":
            return
        if not os.path.isfile(self.exe):
            self.text, self.problem = f"rclone.exe is missing: {self.exe}", True
            return
        self.state, self.text, self.problem = "signing in", "Sign in on the Box page in the browser, then close that window", False
        threading.Thread(target=self._sign_in, daemon=True).start()

    def _sign_in(self):
        rclone = None
        try:
            rclone = self._rclone = self.make(self.exe)
            rclone.start(rclone.ask())
            self._look(rclone)
            if self._rclone is not rclone:
                raise BoxError("Signed out")
        except Exception as e:                   # whatever is wrong: say it, never take the recording down
            if rclone:
                rclone.close()
            if self._rclone is rclone:
                self._rclone, self.state = None, "off"
                self.text, self.problem = f"Not signed in to Box: {e}", True
            return
        self.state, self.text = "on", "Signed in"
        threading.Thread(target=self._loop, args=(rclone,), daemon=True).start()

    def _look(self, rclone):
        """The folder must be there: a second one with the same name must not be started."""
        try:
            rclone.call("operations/list", fs=self.target, remote="", opt={"dirsOnly": True, "noModTime": True})
        except BoxError as e:
            raise BoxError(f"this account cannot open {self.target[4:]} ({e})") from None

    def sign_out(self):
        rclone, self._rclone = self._rclone, None
        self.state, self.text, self.problem, self.left = "off", "Not signed in: recordings are not uploaded", False, 0
        if rclone:
            rclone.close()
        self._wake.set()

    def now(self):
        """Do not wait for the next round."""
        self._wake.set()

    # ---- upload ----
    def _loop(self, rclone):
        while self._rclone is rclone:
            try:
                text, problem = self.round(rclone), False
            except Exception as e:
                text, problem = f"Upload interrupted, tried again: {e}", True
            if self._rclone is not rclone:
                return
            self.text, self.problem = text, problem
            self._wake.wait(EVERY_S)
            self._wake.clear()

    def _say(self, rclone, text):
        if self._rclone is rclone:
            self.text = text

    def round(self, rclone):
        """The pictures of the running recording. If none runs, every finished one that is not on Box yet. -> text"""
        folder, live, failed = self.folder, self.recording, []
        if not os.path.isdir(folder):
            self.left = 0
            return "Signed in. The folder in Save in is not there yet"
        waiting, others = self._finished(folder, live)
        self.left = len(waiting) + bool(live)
        if live:
            self._live(rclone, live)
            return "Pictures are uploaded while recording, the tables after Stop"
        if others:                               # the pickup program is recording: leave it the processor and the network
            return "Waits until the pickup program has finished its recording"
        for path in waiting:
            if self.recording:                   # started meanwhile: that one first
                return "Uploading"
            name = os.path.basename(path)
            self._say(rclone, f"Uploading {name}" + (f" and {self.left - 1} more" if self.left > 1 else ""))
            try:
                self._all(rclone, path, name)
            except (BoxError, OSError) as e:
                if rclone.closed:
                    raise
                failed.append(f"{name}: {e}")
                continue
            with open(self.done_file, "a", encoding="utf-8") as f:
                f.write(f"{self.target}/{name}\n")
            self.left -= 1
        stacks = os.path.join(folder, STACKS)
        if time.monotonic() >= self._stacks_at and os.path.isdir(stacks):
            rclone.run("sync/copy", srcFs=stacks, dstFs=f"{self.target}/{STACKS}", _config={"UpdateOlder": True})
            self._stacks_at = time.monotonic() + STACKS_S
        if failed:
            raise BoxError("; ".join(failed)[:300])
        return f"All recordings are on Box ({time.strftime('%H:%M')})"

    def _live(self, rclone, path):
        """Only pictures: the tables still grow. A picture of the last seconds may still be half written."""
        rclone.run("sync/copy", srcFs=path, dstFs=f"{self.target}/{os.path.basename(path)}",
                   _config={"IgnoreExisting": True}, _filter={"IncludeRule": ["/pictures/**"], "MinAge": "5s"})

    def _all(self, rclone, path, name):
        there = f"{self.target}/{name}"
        rclone.run("sync/copy", srcFs=path, dstFs=there, _config={"IgnoreExisting": True})
        found = rclone.run("operations/check", srcFs=path, dstFs=there, oneWay=True, _config={"SizeOnly": True})
        if not found.get("success"):
            raise BoxError(found.get("status") or "not all files are the same on Box")

    def _finished(self, folder, live):
        """(recordings that are stopped and not on Box yet, the newest first; whether another one is running).
        Nothing else in the folder is touched."""
        try:
            with open(self.done_file, encoding="utf-8") as f:
                done = set(f.read().splitlines())
        except OSError:
            done = set()
        out, others = [], False
        with os.scandir(folder) as there:
            names = sorted((e.name for e in there if e.is_dir()), reverse=True)
        for name in names:
            path = os.path.join(folder, name)
            info = os.path.join(path, "info.json")
            if f"{self.target}/{name}" in done or live and os.path.normcase(path) == os.path.normcase(live):
                continue
            try:
                with open(info, encoding="utf-8") as f:
                    told = json.load(f)
                if told.get("program") != "Transfer Pearl Recorder":
                    continue
                if not told.get("stopped"):
                    with os.scandir(path) as files:
                        if time.time() - max(e.stat().st_mtime for e in files) < LEFT_ALONE_S:
                            others = True
                            continue
            except (OSError, ValueError, AttributeError):
                continue
            out.append(path)
        return out, others
