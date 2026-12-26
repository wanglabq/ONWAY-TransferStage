"""
Transfer Pearl recorder: Start / Stop, folder and picture rate.

Records the Pearl camera at a low rate together with every input made in the
stage and temperature windows. See README.md in this folder. record.py does the
recording; this file is the window.
"""
import configparser
import ctypes
import os
import queue
import re
import shutil
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import box
import names as nm
import record

sys.path.insert(0, os.path.join(record.REPO, "StageControl"))
import ui_theme as ui  # noqa: E402
from ui_theme import T  # noqa: E402

SETTINGS = os.path.join(record.HERE, "recorder.ini")
TEMP_CONFIGS = (r"C:\GitHub\ONWAY-TransferStage\TempControl\TempConfig.ini",   # the copy in use on Pearl's PC
                os.path.join(record.REPO, "TempControl", "TempConfig.ini"))
RCLONE = os.path.join(record.HERE, "rclone.exe")
RATES = ("1", "2", "5", "10", "60")
MIN_EVERY, MAX_EVERY = 0.5, 3600
SIZES = (("Full", record.FULL_SIZE), ("1600 px", 1600))
START_FREE = 2e9
HELP = (
    "Start makes a new folder in Save in and records until Stop. Changing a setting never changes a recording "
    "that is already running.\n\n"
    "Keep these open: the Pearl Camera window (pictures), the stage window and the temperature window (inputs). "
    "Each has a line under Programs. If one is closed, the rest is still recorded, and it is picked up again when it opens.\n\n"
    "Pictures: one every so many seconds. Full keeps all camera pixels, 1600 px needs about a tenth of the space.\n\n"
    "Whose recording it is: Photo takes the flake from the name of its Owl photo, Device takes project and device from the "
    "device's folder on the drive. All of it can be typed too, and all of it is optional. On stamp: the flakes that hang there "
    "already. Folder shows the name of the folder that Start makes. Project and device are kept for the next recording, the "
    "flakes are not.\n\n"
    "Box: Sign in opens Box's own page in a private browser window. Sign in there, press Grant access, and close that window. "
    "From then on every recording in Save in goes to Box by itself: pictures while you record, the rest after Stop. "
    "Recordings of the pickup program go there once they are finished. The sign-in is not kept: it ends with Sign out or "
    "when this window closes. Leave the window open until it says that all recordings are on Box.\n\n"
    "In the folder:\n"
    "names.json - flake, project, device, the flake's photo and the device's folder\n"
    "inputs.csv - every step, hold, typed position, speed, Stop, setpoint and setting, with its time\n"
    "pictures.csv - time of each picture, with the position and temperature at that moment\n"
    "readings.csv - position and temperature whenever they change\n"
    "pictures - the pictures (JPEG)\n\n"
    "The recorder only reads. It cannot move the stage, change the temperature or change the camera.")


def size_text(n):
    return f"{n / 1e9:.2f} GB" if n >= 1e9 else f"{n / 1e6:.0f} MB"


def free_space(path):
    """Free bytes where `path` is or would be made; None if it cannot be told."""
    path = os.path.abspath(path)
    while not os.path.isdir(path):
        parent = os.path.dirname(path)
        if parent == path:
            return None
        path = parent
    try:
        return shutil.disk_usage(path).free
    except OSError:
        return None


class RecorderWindow(tk.Tk):
    def __init__(self, settings=SETTINGS):
        super().__init__()
        self.settings = settings
        cfg = self.cfg = record.read_ini(settings)
        for section in ("Recorder", "Sources"):
            if not cfg.has_section(section):
                cfg.add_section(section)
        stage = cfg.get("Sources", "stage_config",
                        fallback=os.path.join(record.REPO, "StageControl", "config.ini"))
        temp = cfg.get("Sources", "temp_config",
                       fallback=next((p for p in TEMP_CONFIGS if os.path.isfile(p)), TEMP_CONFIGS[-1]))
        self.recorder = record.Recorder(stage, temp)
        self.rec, self.busy, self._drawn, self._results = None, "", 0, queue.Queue()
        self.closed = False
        self.box_link = box.Uploader(cfg.get("Box", "rclone", fallback=RCLONE), os.path.join(os.path.dirname(settings), "box_done.txt"),
                                     cfg.get("Box", "folder", fallback=box.FOLDER))

        self.title("TRANSFER PEARL RECORDER")
        self.geometry("760x790")
        self.minsize(760, 790)
        self.configure(bg=T["bg"])
        icon = os.path.join(record.REPO, "MotionControl", "game.ico")
        if os.path.exists(icon):
            try:
                self.iconbitmap(icon)
            except tk.TclError:
                pass
        self.folder = tk.StringVar(self, cfg.get("Recorder", "folder", fallback=os.path.join(
            os.path.expanduser("~"), "Desktop", "transfer_pearl", "recordings")))
        self.name = tk.StringVar(self, nm.WHAT)
        kept = {k: cfg.get("Names", k, fallback="") for k in ("project", "device", "device_folder", "device_step")}
        self.flake, self.on_stamp = tk.StringVar(self), tk.StringVar(self)
        self.project, self.device = (tk.StringVar(self, kept[k] if nm.NAME.fullmatch(kept[k]) else "") for k in ("project", "device"))
        self.photo = {"flake": "", "flake_photo": ""}              # a photo or folder counts only for the name it was chosen with
        self.place = {k: kept[k] for k in ("device", "device_folder", "device_step")}
        self.every = tk.StringVar(self, cfg.get("Recorder", "picture_every_s", fallback="2"))
        self.size = tk.StringVar(self, cfg.get("Recorder", "picture_size", fallback=SIZES[0][0]))
        if self.size.get() not in dict(SIZES):
            self.size.set(SIZES[0][0])
        self._build()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._refresh)

    # ---- layout ----
    def _build(self):
        main = tk.Frame(self, bg=T["bg"])
        main.pack(fill="both", expand=True, padx=4, pady=4)
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(4, weight=1)

        card = ui.card(main, row=0, column=0, sticky="ew", pady=(0, 4))
        row = ui.frame(card)
        row.pack(fill="x", padx=8, pady=(6, 4))
        ui.label(row, "Record", "title", True).pack(side="left", padx=(0, 6))
        ui.button(row, "?", lambda: ui.popup(self, "Transfer Pearl Recorder", HELP), 2).pack(side="left")
        self.main_btn = ui.button(row, "Start", self._start_stop, 14, height=2)
        self.main_btn.configure(font=ui.font("stop", True), bd=2)
        self.main_btn.pack(side="right")
        self.clock = ui.label(row, "Not recording", "title", True, fg=T["text_dim"])
        self.clock.pack(side="right", padx=14)

        grid = ui.frame(card)
        grid.pack(fill="x", padx=8, pady=(0, 8))
        grid.grid_columnconfigure(1, weight=1)
        ui.label(grid, "Save in", anchor="w").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=3)
        self.folder_entry = ui.entry(grid, self.folder, 50, "label")
        self.folder_entry.grid(row=0, column=1, sticky="ew", pady=3)
        self.browse_btn = ui.button(grid, "Browse", self._browse, 8)
        self.browse_btn.grid(row=0, column=2, padx=(6, 0))
        ui.button(grid, "Open", self._open_folder, 6).grid(row=0, column=3, padx=(4, 0))
        self.name_entries = self._names(grid)
        ui.label(grid, "Pictures", anchor="w").grid(row=6, column=0, sticky="w", padx=(0, 8), pady=3)
        line = ui.frame(grid)
        line.grid(row=6, column=1, columnspan=3, sticky="w", pady=3)
        ui.label(line, "one every").pack(side="left", padx=(0, 4))
        self.every_entry = ui.entry(line, self.every, 5, "label", "center")
        self.every_entry.pack(side="left")
        ui.label(line, "s").pack(side="left", padx=(4, 8))
        self.locked = [self.folder_entry, self.browse_btn, self.photo_btn, self.device_btn, *self.name_entries, self.every_entry]
        self._choices(line, self.every, RATES, 3)
        ui.label(line, "Size").pack(side="left", padx=(14, 6))
        self._choices(line, self.size, [name for name, _ in SIZES], 7)
        for e in (self.folder_entry, *self.name_entries, self.every_entry):
            e.bind("<Return>", lambda _e: self.focus_set())

        card = ui.card(main, row=1, column=0, sticky="ew", pady=(0, 4))
        ui.label(card, "Programs", "title", True, anchor="w").pack(fill="x", padx=8, pady=(6, 2))
        grid = ui.frame(card)
        grid.pack(fill="x", padx=8, pady=(0, 6))
        grid.grid_columnconfigure(2, weight=1)
        self.source_labels = {}
        for r, source in enumerate(self.recorder.sources):
            dot = ui.label(grid, "\u25cf")
            dot.grid(row=r, column=0, padx=(0, 4))
            ui.label(grid, source.name, width=12, anchor="w").grid(row=r, column=1, sticky="w", pady=1)
            text = ui.label(grid, "", fg=T["text_dim"], anchor="w")
            text.grid(row=r, column=2, sticky="ew")
            now = ui.label(grid, "", fg=T["text"], anchor="e")
            now.grid(row=r, column=3, sticky="e")
            self.source_labels[source] = dot, text, now

        card = ui.card(main, row=2, column=0, sticky="ew", pady=(0, 4))
        ui.label(card, "Box", "title", True).pack(side="left", padx=8, pady=6)
        self.box_btn = ui.button(card, "Sign in", self._box_sign, 10)
        self.box_btn.pack(side="right", padx=8)
        self.box_text = ui.label(card, "", fg=T["text_dim"], anchor="w", justify="left", wraplength=540)
        self.box_text.pack(side="left", fill="x", expand=True)

        card = ui.card(main, row=3, column=0, sticky="ew", pady=(0, 4))
        self.totals = ui.label(card, "", anchor="w")
        self.totals.pack(fill="x", padx=8, pady=(6, 0))
        self.status = ui.label(card, "", fg=T["text_dim"], anchor="w", justify="left", wraplength=720)
        self.status.pack(fill="x", padx=8, pady=(0, 6))
        self.message = ""

        card = ui.card(main, row=4, column=0, sticky="nsew")
        ui.label(card, "Recorded inputs", "title", True, anchor="w").pack(fill="x", padx=8, pady=(6, 4))
        self.box = tk.Text(card, height=8, wrap="word", bg=ui.UI_BG, fg=ui.UI_FG, font=ui.font("small"), state="disabled")
        self.box.pack(fill="both", expand=True, padx=8, pady=(0, 8))

    def _names(self, grid):
        """Rows 1 to 5: whose recording it is. Only what can be a name can be typed, so Start never fails for it."""
        one = (self.register(lambda text: not text or bool(nm.NAME.fullmatch(text))), "%P")
        more = (self.register(lambda text: bool(re.fullmatch(r"[A-Za-z0-9_, -]*", text))), "%P")
        entries = []

        def field(parent, text, var, row, width=50, check=None):
            ui.label(grid, text, anchor="w").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=3)
            e = ui.entry(parent, var, width, "label")
            if check:
                e.configure(validate="key", validatecommand=check)
            entries.append(e)
            return e
        field(grid, "Flake", self.flake, 1, check=one).grid(row=1, column=1, sticky="ew", pady=3)
        self.photo_btn = ui.button(grid, "Photo", self._choose_photo, 8)
        self.photo_btn.grid(row=1, column=2, padx=(6, 0))
        field(grid, "On stamp", self.on_stamp, 2, check=more).grid(row=2, column=1, sticky="ew", pady=3)
        ui.label(grid, "flakes already there", "small", fg=T["text_dim"], anchor="w").grid(
            row=2, column=2, columnspan=2, sticky="w", padx=6)
        both = ui.frame(grid)
        both.grid(row=3, column=1, sticky="ew", pady=3)
        both.grid_columnconfigure((0, 2), weight=1)
        field(both, "Project", self.project, 3, 20, one).grid(row=0, column=0, sticky="ew")
        ui.label(both, "Device").grid(row=0, column=1, padx=8)
        e = ui.entry(both, self.device, 20, "label")
        e.configure(validate="key", validatecommand=one)
        e.grid(row=0, column=2, sticky="ew")
        entries.append(e)
        self.device_btn = ui.button(grid, "Device", self._choose_device, 8)
        self.device_btn.grid(row=3, column=2, padx=(6, 0))
        field(grid, "What", self.name, 4).grid(row=4, column=1, sticky="ew", pady=3)
        ui.label(grid, "such as dome pickup", "small", fg=T["text_dim"], anchor="w").grid(
            row=4, column=2, columnspan=2, sticky="w", padx=6)
        ui.label(grid, "Folder", anchor="w").grid(row=5, column=0, sticky="w", padx=(0, 8), pady=3)
        self.called = ui.label(grid, "", "small", fg=T["text_dim"], anchor="w")
        self.called.grid(row=5, column=1, columnspan=3, sticky="ew", pady=3)
        return entries

    def _choices(self, parent, var, names, width):
        buttons = {}
        for name in names:
            b = buttons[name] = ui.button(parent, name, lambda n=name: var.set(n), width)
            b.pack(side="left", padx=(0, 4))
            self.locked.append(b)

        def paint(*_):
            for name, b in buttons.items():
                on = name == var.get().strip()
                ui.paint(b, on)
                b.configure(disabledforeground=ui.ACTIVE_FG if on else T["text_dim"])
        var.trace_add("write", paint)
        paint()

    # ---- actions ----
    def _browse(self):
        path = filedialog.askdirectory(initialdir=self.folder.get(), title="Folder for the recordings")
        if path:
            self.folder.set(os.path.normpath(path))

    def _choose_photo(self):
        path = filedialog.askopenfilename(title="Owl photo of the flake", filetypes=(
            ("Photos", "*.jpg *.jpeg *.png *.tif *.tiff *.bmp"), ("All files", "*.*")))
        if path:
            flake = nm.flake_of(path)
            if not nm.NAME.fullmatch(flake):
                self.message = "The name of that photo tells no flake. Type the flake."
                return
            self.flake.set(flake)
            self.photo = {"flake": flake, "flake_photo": os.path.normpath(path)}

    def _choose_device(self):
        path = filedialog.askdirectory(title="Folder of the device, or of its step (such as 11BottomTransfer)")
        if path:
            try:
                project, device, folder, step = nm.device_of(path)
            except ValueError as e:
                self.message = f"{e} Choose the folder that has the device's name."
                return
            self.project.set(project or self.project.get())
            self.device.set(device)
            self.place = dict(device=device, device_folder=folder, device_step=step)

    def names_now(self):
        """names.json of a recording that starts now."""
        flake, device = self.flake.get(), self.device.get()
        photo = self.photo["flake_photo"] if flake and flake == self.photo["flake"] else ""
        place = self.place if device and device == self.place["device"] else {}
        return {"project": self.project.get(), "device": device, "flake": flake, "flake_photo": photo,
                "on_the_stamp": re.findall(r"[^\s,]+", self.on_stamp.get()),
                "device_folder": place.get("device_folder", ""), "device_step": place.get("device_step", "")}

    def _open_folder(self):
        path = self.rec.folder if self.rec else self.folder.get().strip()
        if os.path.isdir(path):
            os.startfile(path)
        else:
            self.message = "That folder does not exist yet. Start makes it."

    def _box_sign(self):
        if self.box_link.state == "off":
            self.box_link.sign_in()
        elif self._may_leave_box("Sign out"):
            self.box_link.sign_out()

    def _may_leave_box(self, what):
        return self.box_link.state != "on" or not self.box_link.left or messagebox.askyesno(
            "Box", f"{self.box_link.left} recording(s) are not completely on Box yet. They stay in Save in and are uploaded "
            f"after the next sign-in.\n\n{what} now?", parent=self)

    def _start_stop(self):
        if self.busy:
            return
        if self.recorder.active:
            self._stop()
        else:
            self._start()

    def _start(self):
        folder = self.folder.get().strip()
        try:
            every = float(self.every.get().replace(",", "."))
        except ValueError:
            every = 0
        if not MIN_EVERY <= every <= MAX_EVERY:
            self.message = f"Pictures: type {MIN_EVERY:g} to {MAX_EVERY} seconds."
            return
        if not os.path.isabs(folder):
            self.message = "Choose a folder with Browse."
            return
        free = free_space(folder)
        if free is not None and free < START_FREE:
            self.message = f"Only {size_text(free)} free there. Choose another folder."
            return
        missing = [f"{s.name}: {s.text}" for s in self.recorder.sources if not s.ok]
        if missing and not messagebox.askyesno(
                "Start recording?", "Not everything can be recorded now:\n\n" + "\n".join(missing) +
                "\n\nIt will be added as soon as it is there. Start anyway?", parent=self):
            return
        self._save_settings(folder, every)
        names, size = self.names_now(), dict(SIZES)[self.size.get()]
        name = nm.title(self.name.get().strip(), names)

        def start():
            rec = self.recorder.start(folder, name, every, size)
            if any(names.values()):
                rec.save_names(names, nm.line(names))
            return rec
        self._work("Starting...", start, self._started)

    def _started(self, rec):
        self.rec, self._drawn, self.message = rec, 0, ""
        self.box.configure(state="normal")
        self.box.delete("1.0", "end")
        self.box.configure(state="disabled")
        self._keep_awake(True)

    def _stop(self, then=None):
        def done(rec):
            self._keep_awake(False)
            self.rec = rec
            self.message = rec.problem or f"Saved in {rec.folder}"
            self.flake.set("")               # an old flake must not get into the next recording
            self.on_stamp.set("")
            self.box_link.left += 1          # until it has looked itself
            self.box_link.recording = None   # before it is woken, or it would wait for the next round
            self.box_link.now()
            if then:
                then()
        self._work("Saving...", self.recorder.stop, done)

    def _work(self, text, job, done):
        """Slow disks must not freeze the window."""
        self.busy = text

        def run():
            try:
                self._results.put((done, job(), None))
            except Exception as e:
                self._results.put((done, None, e))
        threading.Thread(target=run, daemon=True).start()

    def _save_settings(self, folder, every):
        self.cfg["Recorder"].update(folder=folder, picture_every_s=f"{every:g}", picture_size=self.size.get())
        names = self.names_now()
        self.cfg["Names"] = {k: names[k] for k in ("project", "device", "device_folder", "device_step")}
        try:
            with open(self.settings, "w", encoding="utf-8") as f:
                self.cfg.write(f)
        except (OSError, configparser.Error):
            pass

    @staticmethod
    def _keep_awake(on):
        """The PC must not go to sleep during a recording. The screen still may."""
        ctypes.windll.kernel32.SetThreadExecutionState(0x80000000 | (1 if on else 0))

    def _on_close(self):
        if self.busy:
            return
        if self.recorder.active:
            if messagebox.askyesno("Recording", "Stop the recording and close?", parent=self):
                self._stop(then=self._on_close)
            return
        if self._may_leave_box("Close"):
            self._close()

    def _close(self):
        self.closed = True
        self.box_link.sign_out()
        self.recorder.close()
        self.destroy()

    # ---- display ----
    def _refresh(self):
        while not self._results.empty():
            done, result, error = self._results.get()
            self.busy = ""
            if error is None:
                done(result)
            else:
                self.message = f"Could not do that: {getattr(error, 'strerror', None) or error}"
        if self.closed:
            return
        active, rec = self.recorder.active, self.rec
        ui.show(self.main_btn, text="Stop" if active else "Start", fg="red" if active else ui.UI_FG,
                  activeforeground="red" if active else ui.ACTIVE_FG, activebackground=ui.UI_BG if active else ui.ACTIVE_BG,
                  state="disabled" if self.busy else "normal")
        for w in self.locked:
            ui.show(w, state="disabled" if active or self.busy else "normal")
        ui.show(self.called, text=os.path.basename(active.folder) if active else
                "<date>_<time> " + nm.title(self.name.get().strip(), self.names_now()))
        link = self.box_link
        link.folder = self.folder.get().strip()
        link.recording = active.folder if active else None
        ui.show(self.box_text, text=link.text, fg=T["accent2"] if link.problem else T["text_dim"])
        ui.show(self.box_btn, text={"off": "Sign in", "on": "Sign out"}.get(link.state, "Cancel"))
        if self.busy:
            ui.show(self.clock, text=self.busy, fg=T["text_dim"])
        elif active:
            s = int(active.elapsed())
            ui.show(self.clock, text=f"\u25cf REC  {s // 3600}:{s // 60 % 60:02d}:{s % 60:02d}", fg=T["accent2"])
        else:
            ui.show(self.clock, text="Not recording", fg=T["text_dim"])

        def num(values, key, fmt):
            v = values.get(key)
            return "--" if v is None else fmt.format(v)
        for source, (dot, text, now) in self.source_labels.items():
            v = source.values
            ui.show(dot, fg={True: T["accent3"], None: "#ED6C02", False: T["accent2"]}[source.ok])
            ui.show(text, text=source.text)
            if source is self.recorder.stage and v:
                ui.show(now, text=f"X {num(v, 'x_mm', '{:.4f}')}  Y {num(v, 'y_mm', '{:.4f}')}  "
                                    f"Z {num(v, 'z_mm', '{:.4f}')} mm  R {num(v, 'r_deg', '{:.3f}')}\u00b0")
            elif source is self.recorder.temperature and v:
                ui.show(now, text=f"{num(v, 'temperature_c', '{:.1f}')} \u00b0C, set {num(v, 'setpoint_c', '{:.1f}')} \u00b0C")
            else:
                ui.show(now, text="")
        if rec:
            per_hour = rec.bytes / rec.pictures.rows * 3600 / rec.every if rec.pictures.rows else 0
            ui.show(self.totals, text=f"{rec.pictures.rows} pictures   {rec.input_count} inputs   {size_text(rec.bytes)}"
                      + (f"   (about {size_text(per_hour)} per hour)" if per_hour else "")
                      + (f"   {rec.missed} pictures missed" if rec.missed else ""))
            count = rec.line_count
            if count > self._drawn:
                ui.add_lines(self.box, "\n".join(list(rec.lines)[-(count - self._drawn):]))
                self._drawn = count
        else:
            ui.show(self.totals, text="Choose where to save, then press Start.")
        problem = active.problem if active else ""
        ui.show(self.status, text=problem or self.message or (f"Saving to {active.folder}" if active else ""),
                  fg=T["accent2"] if problem else T["text_dim"])
        self.after(250, self._refresh)


if __name__ == "__main__":
    RecorderWindow().mainloop()
