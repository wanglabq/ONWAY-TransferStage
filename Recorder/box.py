"""
Uploads every finished recording to Box, by itself.

record.py starts this file as a program of its own when a recording has stopped,
whichever program made it (the recorder window or the pickup program). It uploads
what is not on Box yet, compares it, and ends. It goes on when those windows are
closed, and what is left is uploaded after the next recording or when the recorder
window is opened.

A person signs in once, on Box's own page (the recorder window opens it). This
program never sees the password. What Box gives in return is kept in the folder
HOME, encrypted by rclone (https://rclone.org) with a random key that Windows
protects for this Windows account on this PC. Whoever uses the same Windows account
can use it. Sign out in the window deletes it; on box.com it can be ended under
Account Settings.

Nothing is ever deleted or replaced on Box, except the pages in "Stacks", which
grow (Box keeps their older versions).
"""
import base64
import configparser
import ctypes
import json
import os
import re
import secrets
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.request
import webbrowser
from ctypes import wintypes

HERE = os.path.dirname(os.path.abspath(__file__))
SETTINGS = os.path.join(HERE, "recorder.ini")
HOME = os.path.join(os.path.expanduser("~"), ".pearl-recorder")
RCLONE = os.path.join(HERE, "rclone.exe")
FOLDER = "Wang Lab AI/auto2Dtransfer"        # on Box
STACKS = "Stacks"                            # the stack records of the pickup program, beside the recordings
SIGN_IN_S = 300
AGAIN_S, GIVE_UP_S = 60, 6 * 3600            # without a connection
LEFT_ALONE_S = 12 * 3600                     # a recording that was never stopped is uploaded after this time
EDGE = tuple(os.path.join(os.environ.get(p, ""), "Microsoft", "Edge", "Application", "msedge.exe")
             for p in ("ProgramFiles(x86)", "ProgramFiles"))
QUIET = 0x08000000 | 0x00004000              # no console window, below normal priority: the live view comes first
SIGN_IN = "Not signed in: recordings are only in the folder above"

_open = urllib.request.build_opener(urllib.request.ProxyHandler({})).open


class BoxError(Exception):
    pass


class SignedOut(BoxError):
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
    """key: opens the encrypted file `kept`. Without them everything stays in memory."""

    def __init__(self, exe, kept="", key=""):
        self.exe, self.kept, self.key = exe, kept, key
        self.job, self.process, self.asking, self.closed = _Job(), None, None, False

    def _run(self, args, env=None, out=subprocess.DEVNULL, kept=""):
        p = subprocess.Popen([self.exe, *args, "--config", kept, "--ask-password=false"], env={**os.environ, **(env or {})}, stdin=subprocess.DEVNULL,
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

    def protect(self):
        """An empty file that is encrypted, before anything is written into it."""
        with open(self.kept, "w"):
            pass
        done = subprocess.run([self.exe, "config", "encryption", "set", "--config", self.kept, "--password-command", "cmd /c echo %PEARL_KEY%"],
                              env={**os.environ, "PEARL_KEY": self.key}, stdin=subprocess.DEVNULL, capture_output=True, creationflags=QUIET, timeout=30)
        with open(self.kept, "rb") as f:
            if done.returncode or b"RCLONE_ENCRYPT" not in f.read(200):
                raise BoxError("the sign-in could not be encrypted, so it was not kept")

    def start(self, token=None):
        key = secrets.token_urlsafe(24)
        self._auth = "Basic " + base64.b64encode(f"recorder:{key}".encode()).decode()
        self.process = self._run(["rcd", "--rc-addr", "127.0.0.1:0", "--tpslimit", "10", "--transfers", "2", "--checkers", "2"],
                                 {"RCLONE_RC_USER": "recorder", "RCLONE_RC_PASS": key, **({"RCLONE_CONFIG_PASS": self.key} if self.key else {})},
                                 kept=self.kept)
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

    def run(self, command, go_on=lambda: True, **values):
        """A command that may take long. go_on: False ends it."""
        job = self.call(command, _async=True, **values)["jobid"]
        while True:
            if self.closed or not go_on():
                raise SignedOut("Signed out")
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
                p.wait(5)                        # its files are free then


class _Blob(ctypes.Structure):
    _fields_ = [("size", wintypes.DWORD), ("data", ctypes.POINTER(ctypes.c_char))]


def _windows(function, data):
    """CryptProtectData or CryptUnprotectData: only this Windows account on this PC can read it again."""
    given, out = _Blob(len(data), ctypes.cast(ctypes.create_string_buffer(data, len(data)), ctypes.POINTER(ctypes.c_char))), _Blob()
    if not getattr(ctypes.windll.crypt32, function)(ctypes.byref(given), None, None, None, None, 1, ctypes.byref(out)):
        raise BoxError("Windows could not open the kept sign-in")
    try:
        return ctypes.string_at(out.data, out.size)
    finally:
        ctypes.windll.kernel32.LocalFree(out.data)


class Kept:
    """The files in HOME: key and sign-in, what is on Box, and how the upload stands."""

    def __init__(self, home=None):
        self.home = home or HOME
        self.key_file, self.sign_in, self.done, self.state = (
            os.path.join(self.home, n) for n in ("key.bin", "box.conf", "on_box.txt", "state.json"))

    def signed_in(self):
        return os.path.isfile(self.key_file)

    def key(self):
        with open(self.key_file, "rb") as f:
            return _windows("CryptUnprotectData", f.read()).decode()

    def keep_key(self, key):
        with open(self.key_file, "wb") as f:
            f.write(_windows("CryptProtectData", key.encode()))

    def forget(self):
        for path in (self.key_file, self.sign_in, self.state):       # without the key the rest is of no use
            try:
                os.remove(path)
            except FileNotFoundError:
                pass

    def say(self, text, problem=False, ended=False):
        """For the window. ended: Box does not take the sign-in any more."""
        if not self.signed_in():
            return
        for _ in range(20):
            try:
                with open(self.state + ".new", "w", encoding="utf-8") as f:
                    json.dump(dict(text=text, problem=problem, ended=ended), f)
                return os.replace(self.state + ".new", self.state)
            except OSError:                      # the window is just reading it
                time.sleep(0.05)

    def said(self):
        """(text, problem, ended)"""
        if not self.signed_in():
            return SIGN_IN, False, False
        try:
            with open(self.state, encoding="utf-8") as f:
                told = json.load(f)
            return told["text"], told["problem"], told["ended"]
        except (OSError, ValueError, KeyError):
            return "Signed in", False, False


def settings(path=None):
    cfg = configparser.ConfigParser(interpolation=None)
    cfg.read(path or SETTINGS, encoding="utf-8")
    return (cfg.get("Box", "rclone", fallback=RCLONE), "box:" + cfg.get("Box", "folder", fallback=FOLDER).strip("/"),
            cfg.get("Recorder", "folder", fallback=""))


def sign_in(exe, target, kept, make=Rclone, show=open_private):
    """Box's page, once. Takes as long as the person needs. BoxError: it did not work, and nothing is kept."""
    if not os.path.isfile(exe):
        raise BoxError(f"rclone.exe is missing: {exe}")
    os.makedirs(kept.home, exist_ok=True)
    key = secrets.token_urlsafe(32)
    rclone = make(exe, kept.sign_in + ".new", key)
    try:
        token = rclone.ask(show)
        rclone.protect()
        rclone.start(token)
        try:                                     # it must be there: a second folder of that name must not be started
            rclone.call("operations/list", fs=target, remote="", opt={"dirsOnly": True, "noModTime": True})
        except BoxError as e:
            raise BoxError(f"this account cannot open {target[4:]} ({e})") from None
        rclone.close()
        kept.forget()
        os.replace(rclone.kept, kept.sign_in)
        kept.keep_key(key)
    finally:
        rclone.close()
        if os.path.isfile(rclone.kept):
            os.remove(rclone.kept)


def finished(folder, target, done):
    """(recordings that are stopped and not on Box yet, the newest first; whether another one is running).
    Nothing else in the folder is touched."""
    out, running = [], False
    with os.scandir(folder) as there:
        names = sorted((e.name for e in there if e.is_dir()), reverse=True)
    for name in names:
        path = os.path.join(folder, name)
        if f"{target}/{name}" in done:
            continue
        try:
            with open(os.path.join(path, "info.json"), encoding="utf-8") as f:
                told = json.load(f)
            if told.get("program") != "Transfer Pearl Recorder":
                continue
            if not told.get("stopped"):
                with os.scandir(path) as files:
                    if time.time() - max(e.stat().st_mtime for e in files) < LEFT_ALONE_S:
                        running = True
                        continue
        except (OSError, ValueError, AttributeError):
            continue
        out.append(path)
    return out, running


def upload(rclone, folder, target, kept):
    """One round. -> True if nothing is left, or if a recording is running: its end starts the next round."""
    tried, failed = set(), []
    while True:
        try:
            with open(kept.done, encoding="utf-8") as f:
                done = set(f.read().splitlines())
        except FileNotFoundError:
            done = set()
        waiting, running = finished(folder, target, done)        # anew each time: one may have been started
        if running:                              # leave the camera and the stage the processor and the network
            kept.say("Goes on when the running recording has stopped")
            return True
        left = [p for p in waiting if p not in tried]
        if not left:
            break
        path, name = left[0], os.path.basename(left[0])
        tried.add(path)
        kept.say(f"Uploading {name}" + (f" and {len(left) - 1} more" if len(left) > 1 else ""))
        try:
            there = f"{target}/{name}"
            rclone.run("sync/copy", kept.signed_in, srcFs=path, dstFs=there, _config={"IgnoreExisting": True})
            found = rclone.run("operations/check", kept.signed_in, srcFs=path, dstFs=there, oneWay=True, _config={"SizeOnly": True})
            if not found.get("success"):
                raise BoxError(found.get("status") or "not all files are the same on Box")
        except SignedOut:
            raise
        except (BoxError, OSError) as e:
            failed.append(f"{name}: {e}")
            continue
        with open(kept.done, "a", encoding="utf-8") as f:
            f.write(there + "\n")
    stacks = os.path.join(folder, STACKS)
    if os.path.isdir(stacks):
        rclone.run("sync/copy", kept.signed_in, srcFs=stacks, dstFs=f"{target}/{STACKS}", _config={"UpdateOlder": True})
    if failed:
        raise BoxError("; ".join(failed)[:300])
    kept.say(f"All recordings are on Box ({time.strftime('%d %b %H:%M')})")
    return True


class _Turn:
    """One upload at a time on this PC, and at most one that waits for it."""

    def __init__(self, name):
        self.k = ctypes.WinDLL("kernel32")
        self.k.CreateMutexW.restype = wintypes.HANDLE
        self.k.CreateMutexW.argtypes = (ctypes.c_void_p, wintypes.BOOL, wintypes.LPCWSTR)
        self.k.WaitForSingleObject.argtypes = (wintypes.HANDLE, wintypes.DWORD)
        self.k.ReleaseMutex.argtypes = (wintypes.HANDLE,)
        self.handle = self.k.CreateMutexW(None, False, name)

    def take(self, wait=False):
        return self.k.WaitForSingleObject(self.handle, 0xFFFFFFFF if wait else 0) in (0, 0x80)

    def give(self):
        self.k.ReleaseMutex(self.handle)


def main(path=None, home=None, make=Rclone, again_s=AGAIN_S, give_up_s=GIVE_UP_S):
    kept = Kept(home)
    if not kept.signed_in():
        return
    name = re.sub(r"\W", "_", kept.home)
    waiting, mine = _Turn(f"Local\\pearl-box-next-{name}"), _Turn(f"Local\\pearl-box-{name}")
    if not waiting.take():
        return                                   # that one will see this recording too
    mine.take(wait=True)
    waiting.give()
    rclone, end = None, time.monotonic() + give_up_s
    try:
        while kept.signed_in():
            try:
                exe, target, folder = settings(path)
                if rclone is None:
                    rclone = make(exe, kept.sign_in, kept.key())
                    rclone.start()
                if upload(rclone, folder, target, kept):
                    return
            except SignedOut:
                return
            except Exception as e:               # whatever is wrong: say it, and try again
                ended = bool(re.search(r"invalid_grant|empty token", str(e), re.I))
                late = time.monotonic() > end
                kept.say("Box has ended the sign-in. Sign in again" if ended else
                         f"Not uploaded, goes on after the next recording: {e}" if late else f"Upload interrupted, tried again: {e}", True, ended)
                if ended or late:
                    return
                if rclone:
                    rclone.close()
                    rclone = None
            time.sleep(again_s)
    finally:
        if rclone:
            rclone.close()
        mine.give()


if __name__ == "__main__":
    main()
