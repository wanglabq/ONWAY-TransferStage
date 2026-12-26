"""Run: python -m unittest test_box   (in this folder; needs no Box account: the "Box" here is a folder on this PC)

The tests of rclone itself need rclone.exe, in this folder or where the variable RCLONE_EXE says."""
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unittest
import urllib.error
import urllib.request
from unittest import mock

import box
import PearlRecorder
import record
import test_record
from test_record import wait_for

EXE = os.environ.get("RCLONE_EXE") or os.path.join(box.HERE, "rclone.exe")
real = unittest.skipUnless(os.path.isfile(EXE), "rclone.exe is not here")
MADE_UP = json.dumps(dict(access_token="made-up", token_type="bearer", refresh_token="made-up", expiry="2099-01-01T00:00:00Z"))


class Pretended:
    """In place of rclone: copies between folders."""
    broken, trouble, during = "", "no connection", None

    def __init__(self, exe="", kept="", key=""):
        self.log, self.kept, self.closed = [], kept, False

    def ask(self, show=None):
        return MADE_UP

    def protect(self):
        with open(self.kept, "w"):
            pass

    def start(self, token=None):
        pass

    def call(self, command, fs, **_):
        if not os.path.isdir(fs):
            raise box.BoxError("directory not found")

    def run(self, command, go_on, srcFs, dstFs, _config=None, oneWay=False):
        self.log.append((command, os.path.basename(srcFs)))
        if self.during:
            self.during()
        if not go_on():
            raise box.SignedOut("Signed out")
        if self.broken and self.broken in srcFs:
            raise box.BoxError(self.trouble)
        if command == "operations/check":
            return {"success": True}
        shutil.copytree(srcFs, dstFs, dirs_exist_ok=True)

    def close(self):
        self.closed = True


class Folders(unittest.TestCase):
    def setUp(self):
        d = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.addCleanup(d.cleanup)
        self.dir, self.src, self.dst = d.name, os.path.join(d.name, "src"), os.path.join(d.name, "box")
        self.kept, self.ini = box.Kept(os.path.join(d.name, "home")), os.path.join(d.name, "recorder.ini")
        for path in (self.src, self.dst, self.kept.home):
            os.mkdir(path)
        with open(self.ini, "w", encoding="utf-8") as f:
            f.write(f"[Recorder]\nfolder = {self.src}\n[Box]\nrclone = {EXE}\n")
        real_settings = box.settings
        patch = mock.patch.object(box, "settings", lambda path=None: (real_settings(path)[0], self.dst, real_settings(path)[2]))
        patch.start()
        self.addCleanup(patch.stop)

    def recording(self, name, stopped="2026-12-26 10:00:00", program="Transfer Pearl Recorder", age=60):
        path = os.path.join(self.src, name)
        os.makedirs(os.path.join(path, "pictures"))
        for file, text in (("info.json", json.dumps(dict(program=program, stopped=stopped))), ("inputs.csv", "a"), ("pictures/1.jpg", "JPEG")):
            with open(os.path.join(path, file), "w", encoding="utf-8") as f:
                f.write(text)
            os.utime(os.path.join(path, file), (time.time() - age,) * 2)
        os.utime(os.path.join(path, "pictures"), (time.time() - age,) * 2)
        return path

    def on_box(self):
        return sorted(os.path.relpath(os.path.join(d, f), self.dst).replace("\\", "/") for d, _, files in os.walk(self.dst) for f in files)

    def names(self):
        return {n.split("/")[0] for n in self.on_box()}


class UploadTest(Folders):
    def setUp(self):
        super().setUp()
        self.kept.keep_key("k")

    def upload(self, r):
        return box.upload(r, self.src, self.dst, self.kept)

    def main(self, make, **kw):
        box.main(self.ini, self.kept.home, make, again_s=0.05, **kw)

    def test_only_finished_recordings_and_each_once(self):
        self.recording("A")
        self.recording("not ours", program="Something else")
        os.mkdir(os.path.join(self.src, "private"))
        os.mkdir(os.path.join(self.src, "Stacks"))
        with open(os.path.join(self.src, "Stacks", "page.html"), "w") as f:
            f.write("x")
        r = Pretended()
        self.assertTrue(self.upload(r))
        self.assertEqual(self.on_box(), ["A/info.json", "A/inputs.csv", "A/pictures/1.jpg", "Stacks/page.html"])
        self.assertTrue(self.kept.said()[0].startswith("All recordings are on Box"))
        r.log.clear()
        self.upload(r)
        self.assertEqual(r.log, [("sync/copy", "Stacks")])

    def test_waits_while_something_is_recorded(self):
        self.recording("A")
        self.recording("B")
        r = Pretended()
        r.during = lambda: os.path.isdir(os.path.join(self.src, "C")) or self.recording("C", stopped=None, age=0)   # begins during the first upload
        self.assertTrue(self.upload(r))
        self.assertEqual(self.names(), {"B"})
        self.assertIn("running recording", self.kept.said()[0])

    def test_a_recording_that_was_never_stopped(self):
        self.recording("A", stopped=None, age=13 * 3600)
        self.upload(Pretended())
        self.assertEqual(self.names(), {"A"})

    def test_the_others_go_on_and_the_failed_one_is_tried_again(self):
        for name in "ABC":
            self.recording(name)
        seen = []

        class Once(Pretended):
            def start(r, token=None):
                r.broken = "" if seen else "B"
                seen.append(self.names())
        self.main(Once)
        self.assertEqual((seen, self.names()), ([set(), {"A", "C"}], {"A", "B", "C"}))
        self.assertFalse(self.kept.said()[1])

    def test_no_connection_for_long(self):
        self.recording("A")
        self.main(type("P", (Pretended,), {"broken": "A"}), give_up_s=0.2)
        self.assertEqual(self.kept.said(), ("Not uploaded, goes on after the next recording: A: no connection", True, False))
        self.main(Pretended)
        self.assertEqual(self.names(), {"A"})

    def test_box_ends_the_sign_in(self):
        self.recording("A")
        self.main(type("P", (Pretended,), {"broken": "A", "trouble": "couldn't fetch token: invalid_grant"}))
        self.assertEqual(self.kept.said()[1:], (True, True))
        self.assertTrue(self.kept.signed_in())

    def test_signed_out(self):
        self.recording("A")
        made = []

        class P(Pretended):
            def start(r, token=None):
                made.append(r)
                r.during = self.kept.forget
        self.main(P)
        self.assertEqual((self.on_box(), made[0].closed, os.listdir(self.kept.home)), ([], True, []))
        self.main(P)
        self.assertEqual((len(made), self.kept.said()[0]), (1, box.SIGN_IN))

    def test_two_at_once(self):
        self.recording("A")
        running, most = [], []

        class Slow(Pretended):
            def start(r, token=None):
                running.append(1)
                most.append(len(running))
                time.sleep(0.4)

            def close(r):
                running.pop()
        first = threading.Thread(target=self.main, args=(Slow,))
        first.start()
        time.sleep(0.2)
        self.recording("B")                      # the first one may have looked already
        more = [threading.Thread(target=self.main, args=(Slow,)) for _ in range(3)]
        for t in more:
            t.start()
        for t in (first, *more):
            t.join(10)
        self.assertEqual((most, self.names()), ([1, 1], {"A", "B"}))

    def test_starts_only_for_the_folder_of_the_settings(self):
        with mock.patch.object(record, "HERE", self.dir), mock.patch.object(record.subprocess, "Popen") as start:
            record.upload(self.dir)
            self.assertFalse(start.called)
            record.upload(self.src.upper() + "\\")
            self.assertEqual(start.call_args[0][0][1:], [os.path.join(self.dir, "box.py")])


class WindowTest(test_record.WindowTest):
    """Its own tests run again with someone signed in, and the upload in a thread instead of a program."""

    def setUp(self):
        self.uploads = []
        for name, value in (("upload", lambda folder: self.uploads.append(folder)),):
            patch = mock.patch.object(record, name, value)
            patch.start()
            self.addCleanup(patch.stop)
        super().setUp()

    def open(self):
        super().open()
        w, target = self.window, self.path("box")
        os.makedirs(target, exist_ok=True)
        if w.kept.signed_in():                   # kept since the window was opened the last time
            self.until(lambda: w.box_btn.cget("text") == "Sign out")
            return
        with mock.patch.object(box, "settings", return_value=(__file__, target, "")), mock.patch.object(box, "Rclone", Pretended):
            w.box_btn.invoke()
            self.until(lambda: w.box_btn.cget("text") == "Sign out")

    def test_sign_in_upload_sign_out(self):
        w, folder = self.window, os.path.join(self.dir.name, "out")
        self.assertEqual((w.folder, self.uploads), (folder, [folder] * 2))       # when the window opens, and after the sign-in
        self.record()
        self.assertEqual(self.uploads, [folder] * 3)
        w.kept.say("Box has ended the sign-in", True, True)
        self.until(lambda: (w.box_btn.cget("text"), w.box_text.cget("text")) == ("Sign in", "Box has ended the sign-in"))
        w.kept.say("fine")
        self.until(lambda: w.box_btn.cget("text") == "Sign out")
        with mock.patch.object(PearlRecorder.messagebox, "askyesno", return_value=True):
            w.box_btn.invoke()
        self.until(lambda: (w.box_btn.cget("text"), w.box_text.cget("text")) == ("Sign in", box.SIGN_IN))
        with mock.patch.object(box, "settings", return_value=(__file__, self.path("renamed"), "")), mock.patch.object(box, "Rclone", Pretended):
            w.box_btn.invoke()
            self.until(lambda: "cannot open" in w.box_text.cget("text") and w.box_btn.cget("text") == "Sign in")
        self.assertEqual(os.listdir(w.kept.home), [])


@real
class RcloneTest(Folders):
    def sign_in(self, target=None):
        """All of it but Box's page."""
        box.sign_in(EXE, target or self.dst, self.kept, type("Asked", (box.Rclone,), {"ask": lambda r, show: MADE_UP}))

    def test_the_sign_in_is_kept_encrypted(self):
        self.assertRaisesRegex(box.BoxError, "cannot open", self.sign_in, os.path.join(self.dir, "renamed"))
        self.assertEqual(os.listdir(self.kept.home), [])
        self.sign_in()
        self.assertEqual(sorted(os.listdir(self.kept.home)), ["box.conf", "key.bin"])
        key = self.kept.key()
        for file in os.listdir(self.kept.home):
            with open(os.path.join(self.kept.home, file), "rb") as f:
                data = f.read()
            self.assertFalse(b"made-up" in data or key.encode() in data)
        r = box.Rclone(EXE, self.kept.sign_in, key)
        self.addCleanup(r.close)
        r.start()
        self.assertEqual(r.call("config/listremotes")["remotes"], ["box"])
        self.assertIn("made-up", r.call("config/get", name="box")["token"])
        self.assertNotIn(key, " ".join(r.process.args))
        with self.assertRaises(urllib.error.HTTPError):                # another program on this PC gets nothing
            box._open(urllib.request.Request(r.url + "config/dump", b"{}", {"Content-Type": "application/json"}), timeout=5)

    def test_upload_by_the_program_itself(self):
        self.sign_in()
        name = os.path.basename(self.recording("2026-12-26_10-00-00 manual pickup \u00b5 F1"))
        stacks = os.path.join(self.src, "Stacks")
        os.mkdir(stacks)
        with open(os.path.join(stacks, "page.html"), "w") as f:
            f.write("old")
        code = "import box, sys\nbox.settings = lambda path: (sys.argv[1], sys.argv[2], sys.argv[3])\nbox.main(None, sys.argv[4])"
        run = lambda: subprocess.run([sys.executable, "-B", "-c", code, EXE, self.dst, self.src, self.kept.home], cwd=box.HERE, timeout=30, check=True)
        run()
        self.assertEqual(self.on_box(), [f"{name}/{n}" for n in ("info.json", "inputs.csv", "pictures/1.jpg")] + ["Stacks/page.html"])
        self.assertTrue(self.kept.said()[0].startswith("All"), self.kept.said())
        # a page that has grown replaces the old one; a recording on Box is never replaced
        with open(os.path.join(stacks, "page.html"), "w") as f:
            f.write("new page")
        os.utime(os.path.join(stacks, "page.html"), (time.time() + 60,) * 2)
        with open(os.path.join(self.src, name, "inputs.csv"), "w") as f:
            f.write("changed")
        os.remove(self.kept.done)
        r = box.Rclone(EXE, self.kept.sign_in, self.kept.key())
        self.addCleanup(r.close)
        r.start()
        self.assertRaisesRegex(box.BoxError, "1 differences", box.upload, r, self.src, self.dst, self.kept)
        with open(os.path.join(self.dst, "Stacks", "page.html")) as page, open(os.path.join(self.dst, name, "inputs.csv")) as table:
            self.assertEqual((page.read(), table.read()), ("new page", "a"))

    def test_the_page_is_box_and_can_be_cancelled(self):
        class Stay(urllib.request.HTTPRedirectHandler):
            def redirect_request(self, *a):
                return None
        r, seen = box.Rclone(EXE), []

        def show(url):
            try:
                urllib.request.build_opener(urllib.request.ProxyHandler({}), Stay).open(url, timeout=5)
            except urllib.error.HTTPError as e:
                seen.append(e.headers["Location"])
            threading.Timer(0.5, r.close).start()
        self.assertRaisesRegex(box.BoxError, "Not signed in", r.ask, show)
        self.assertRegex(seen[0], r"^https://app\.box\.com/api/oauth2/authorize\?")

    def test_rclone_ends_when_the_upload_is_killed(self):
        code = "import box, sys, time\nr = box.Rclone(sys.argv[1]); r.start()\nprint(r.url, flush=True)\ntime.sleep(60)"
        p = subprocess.Popen([sys.executable, "-B", "-c", code, EXE], cwd=box.HERE, stdout=subprocess.PIPE, text=True)
        self.addCleanup(p.stdout.close)
        url = p.stdout.readline().strip()

        def answers():
            try:
                box._open(url, timeout=2).close()
            except urllib.error.HTTPError:
                return True
            except OSError:
                return False
            return True
        self.assertTrue(answers())
        subprocess.run(["taskkill", "/F", "/PID", str(p.pid)], capture_output=True)
        p.wait(5)
        wait_for(self, lambda: not answers(), 8)


if __name__ == "__main__":
    unittest.main()
