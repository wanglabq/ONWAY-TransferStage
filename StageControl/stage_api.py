"""The motors of this window are in universal-control (wanglabq/universal-control): station-control/station_control/motors/pearl.py. This finds it, and gives that very module under the old name. There is no copy here.

Its folder: the environment variable UNIVERSAL_CONTROL, or the one line in universal_control.txt beside this file, or the first of the usual places that has what is needed.
"""
import importlib, os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO, HOME = os.path.dirname(HERE), os.path.expanduser("~")
NEEDS = 1                                      # station_control.API: another number there means that this window has to be changed
PLACES = [os.path.join(os.path.dirname(REPO), "universal-control"), os.path.join(HOME, "universal-control"), os.path.join(HOME, "Documents", "GitHub", "universal-control"), r"C:\GitHub\universal-control"]


def folder():
    try:
        with open(os.path.join(HERE, "universal_control.txt"), encoding="utf-8-sig") as f:
            written = f.read().strip()
    except (OSError, ValueError):
        written = ""
    said = os.environ.get("UNIVERSAL_CONTROL") or written
    places = [said] if said else PLACES
    for place in places:
        if os.path.isfile(os.path.join(place, "station-control", "station_control", "motors", "pearl.py")):
            return os.path.join(os.path.abspath(place), "station-control")
    raise ImportError("This window moves its motors through universal-control, and that is not on this PC, or too old. Looked in: " + ", ".join(places)
                      + ". Get the right branch of it (git switch), or write its folder into StageControl/universal_control.txt, one line.")


def motors():
    sys.path.insert(0, folder())
    import station_control
    if station_control.API != NEEDS:
        raise ImportError(f"{station_control.__file__} has version {station_control.API} of its commands, this window needs {NEEDS}. Update both together.")
    return importlib.import_module("station_control.motors.pearl")


try:
    sys.modules[__name__] = motors()
except ImportError as e:
    if sys.stderr is None:                     # started without a console, see PearlStage.bat: else nobody would see why no window comes
        from tkinter import messagebox
        messagebox.showerror("Pearl stage window", str(e))
    raise
