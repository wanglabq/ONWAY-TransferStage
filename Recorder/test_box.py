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
import test_record
from test_record import wait_for

EXE = os.environ.get("RCLONE_EXE") or os.path.join(box.HERE, "rclone.exe")
real = unittest.skipUnless(os.path.isfile(EXE), "rclone.exe is not here")


class Pretended:
    """In place of rclone: copies between folders."""
    sign_in, broken, log = "token", "", []

    def __init__(self, exe):
        self.closed, self.log = False, []

    def ask(self):
        if not self.sign_in:
            raise box.BoxError("Not signed in")
        return self.sign_in

    def start(self, token):
        self.token = token

    def call(self, command, fs, **_):
        if not os.path.isdir(fs):
            raise box.BoxError("directory not found")

    def run(self, command, srcFs, dstFs, _config=None, _filter=None, oneWay=False):
        self.log.append((command, os.path.basename(srcFs), bool(_filter)))
        if self.broken and self.broken in srcFs:
            raise box.BoxError("no connection")
        if command == "operations/check":
            return {"success": True}
        shutil.copytree(srcFs, dstFs, dirs_exist_ok=True, ignore=(lambda d, n: [x for x in n if x.endswith((".csv", ".json"))]) if _filter else None)

    def close(self):
        self.closed = True


class Folders(unittest.TestCase):
    def setUp(self):
        d = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.addCleanup(d.cleanup)
        self.dir, self.src, self.dst = d.name, os.path.join(d.name, "src"), os.path.join(d.name, "box")
        os.mkdir(self.src)
        os.mkdir(self.dst)

    def recording(self, name, stopped="2026-12-26 10:00:00", program="Transfer Pearl Recorder", age=60):
        path = os.path.join(self.src, name)
        os.makedirs(os.path.join(path, "pictures"))
        for file, text in (("info.json", json.dumps(dict(program=program, stopped=stopped))), ("inputs.csv", "a"), ("pictures/1.jpg", "JPEG")):
            with open(os.path.join(path, file), "w", encoding="utf-8") as f:
                f.write(text)
            os.utime(os.path.join(path, file), (time.time() - age,) * 2)
        os.utime(os.path.join(path, "pictures"), (time.time() - age,) * 2)
        return path

    def uploader(self, make):
        u = box.Uploader(__file__, os.path.join(self.dir, "done.txt"), make=make)
        u.target, u.folder = self.dst, self.src
        self.addCleanup(u.sign_out)
        return u

    def on_box(self):
        return sorted(os.path.relpath(os.path.join(d, f), self.dst).replace("\\", "/") for d, _, files in os.walk(self.dst) for f in files)


class UploaderTest(Folders):
    def test_only_finished_recordings_and_each_once(self):
        self.recording("A")
        self.recording("not ours", program="Something else")
        os.mkdir(os.path.join(self.src, "private"))
        os.mkdir(os.path.join(self.src, "Stacks"))
        with open(os.path.join(self.src, "Stacks", "page.html"), "w") as f:
            f.write("x")
        u, r = self.uploader(Pretended), Pretended("")
        self.assertTrue(u.round(r).startswith("All recordings are on Box"))
        self.assertEqual(self.on_box(), ["A/info.json", "A/inputs.csv", "A/pictures/1.jpg", "Stacks/page.html"])
        r.log.clear()
        u.round(r)
        self.assertEqual(r.log, [])

    def test_the_running_recording_first_and_only_its_pictures(self):
        self.recording("A")
        u, r = self.uploader(Pretended), Pretended("")
        u.recording = self.recording("B", stopped=None, age=0)
        u.round(r)
        self.assertEqual((self.on_box(), u.left), (["B/pictures/1.jpg"], 2))

    def test_waits_for_the_pickup_program(self):
        self.recording("A")
        self.recording("B", stopped=None, age=0)
        u, r = self.uploader(Pretended), Pretended("")
        self.assertIn("pickup program", u.round(r))
        self.assertEqual((self.on_box(), u.left), ([], 1))

    def test_a_recording_that_was_never_stopped(self):
        self.recording("A", stopped=None, age=13 * 3600)
        u = self.uploader(Pretended)
        u.round(Pretended(""))
        self.assertIn("A/inputs.csv", self.on_box())

    def test_one_that_fails_is_tried_again(self):
        self.recording("A")
        self.recording("B")
        u, r = self.uploader(Pretended), Pretended("")
        r.broken = "B"
        self.assertRaisesRegex(box.BoxError, "B: no connection", u.round, r)
        self.assertEqual(({n.split("/")[0] for n in self.on_box()}, u.left), ({"A"}, 1))
        r.broken = ""
        u.round(r)
        self.assertEqual(({n.split("/")[0] for n in self.on_box()}, u.left), ({"A", "B"}, 0))

    def test_sign_in_and_out(self):
        self.recording("A")
        u = self.uploader(Pretended)
        u.sign_in()
        wait_for(self, lambda: u.state == "on" and u.text.startswith("All"))
        r = u._rclone
        u.sign_out()
        self.assertEqual((u.state, r.closed, u._rclone), ("off", True, None))
        self.assertEqual([n for n in os.listdir(self.dir) if n not in ("src", "box", "done.txt")], [])

    def test_sign_in_that_does_not_work(self):
        u = self.uploader(type("P", (Pretended,), {"sign_in": ""}))
        u.sign_in()
        wait_for(self, lambda: u.problem)
        self.assertEqual((u.state, u.text), ("off", "Not signed in to Box: Not signed in"))
        u = self.uploader(Pretended)
        u.target = os.path.join(self.dir, "renamed")
        u.sign_in()
        wait_for(self, lambda: u.problem)
        self.assertIn("cannot open", u.text)
        u.exe = os.path.join(self.dir, "none.exe")
        u.sign_in()
        self.assertIn("rclone.exe is missing", u.text)


class WindowTest(test_record.WindowTest):
    """Recording and upload together, in the window. Its own tests run again with someone signed in."""

    def open(self):
        super().open()
        w = self.window
        self.box = os.path.join(self.dir.name, "box")
        os.makedirs(self.box, exist_ok=True)
        w.box_link.exe, w.box_link.make, w.box_link.target = __file__, Pretended, self.box
        w.box_btn.invoke()
        self.until(lambda: w.box_btn.cget("text") == "Sign out")

    def test_upload(self):
        w, name = self.window, os.path.basename(self.record().folder)
        self.until(lambda: "All recordings are on Box" in w.box_text.cget("text"))
        self.assertTrue({"info.json", "inputs.csv", "pictures"} <= set(os.listdir(os.path.join(self.box, name))))
        w.box_link.left = 1
        with mock.patch.object(PearlRecorder.messagebox, "askyesno", return_value=False) as ask:
            w._on_close()
            w.box_btn.invoke()
        self.assertEqual((ask.call_count, w.closed, w.box_link.state), (2, False, "on"))
        w.box_link.left = 0
        w._on_close()
        self.assertTrue(w.closed)
        self.assertEqual(w.box_link.state, "off")


@real
class RcloneTest(Folders):
    def local(self):
        """The real rclone, without the Box page: it copies between folders."""
        return type("Local", (box.Rclone,), {"ask": lambda r: None})

    def test_upload(self):
        path = self.recording("2026-12-26_10-00-00 manual pickup \u00b5 F1", stopped=None)
        name = os.path.basename(path)
        with open(os.path.join(path, "pictures", "2.jpg"), "w") as f:
            f.write("just written")
        u = self.uploader(self.local())
        u.exe, u.recording = EXE, path
        u.sign_in()
        wait_for(self, lambda: self.on_box() or u.problem)
        self.assertEqual((self.on_box(), u.problem), ([f"{name}/pictures/1.jpg"], False))
        with open(os.path.join(path, "info.json"), "w", encoding="utf-8") as f:
            json.dump(dict(program="Transfer Pearl Recorder", stopped="now"), f)
        stacks = os.path.join(self.src, "Stacks")
        os.mkdir(stacks)
        with open(os.path.join(stacks, "page.html"), "w") as f:
            f.write("old")
        u.recording = None
        u.now()
        wait_for(self, lambda: u.text.startswith("All") or u.problem)
        self.assertEqual(self.on_box(), [f"{name}/{n}" for n in ("info.json", "inputs.csv", "pictures/1.jpg", "pictures/2.jpg")]
                         + ["Stacks/page.html"])
        # a page that has grown replaces the old one; a recording on Box is never replaced
        with open(os.path.join(stacks, "page.html"), "w") as f:
            f.write("new page")
        os.utime(os.path.join(stacks, "page.html"), (time.time() + 60,) * 2)
        with open(os.path.join(path, "inputs.csv"), "w") as f:
            f.write("changed")
        os.remove(u.done_file)
        u._stacks_at = float("-inf")
        self.assertRaisesRegex(box.BoxError, "1 differences", u.round, u._rclone)
        u._stacks_at = float("-inf")
        os.remove(os.path.join(path, "info.json"))
        u.round(u._rclone)
        with open(os.path.join(self.dst, "Stacks", "page.html")) as page, open(os.path.join(self.dst, name, "inputs.csv")) as table:
            self.assertEqual((page.read(), table.read()), ("new page", "a"))
        process = u._rclone.process
        u.sign_out()
        self.assertIsNotNone(process.wait(5))

    def test_the_sign_in_is_kept_in_memory_only(self):
        r = box.Rclone(EXE)
        self.addCleanup(r.close)
        r.start('{"access_token":"made-up","token_type":"bearer","refresh_token":"made-up","expiry":"2099-01-01T00:00:00Z"}')
        self.assertEqual(r.call("config/listremotes")["remotes"], ["box"])
        self.assertEqual(r.call("config/paths")["config"], "")
        self.assertNotIn("made-up", " ".join(r.process.args))
        with self.assertRaises(urllib.error.HTTPError):                # another program on this PC gets nothing
            box._open(urllib.request.Request(r.url + "config/dump", b"{}", {"Content-Type": "application/json"}), timeout=5)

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

    def test_rclone_ends_when_the_window_is_killed(self):
        code = ("import box, os, sys\nr = box.Rclone(sys.argv[1]); r.start()\nprint(r.url, flush=True)\n"
                "import time; time.sleep(60)")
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
