"""The heater controller of this window is in universal-control (wanglabq/universal-control): station-control/station_control/heaters/otc9600.py. This finds it, and gives that very module under this name. There is no copy here.

Its folder: the environment variable UNIVERSAL_CONTROL, or the one line in universal_control.txt beside this file or in StageControl, or the first of the usual places that has what is needed.
"""
import importlib, os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO, HOME = os.path.dirname(HERE), os.path.expanduser("~")
NEEDS = 1                                      # station_control.heaters.API: another number there means that this window has to be changed
PLACES = [os.path.join(os.path.dirname(REPO), "universal-control"), os.path.join(HOME, "universal-control"), os.path.join(HOME, "Documents", "GitHub", "universal-control"), r"C:\GitHub\universal-control"]


def _written():
    for place in (HERE, os.path.join(REPO, "StageControl")):
        try:
            with open(os.path.join(place, "universal_control.txt"), encoding="utf-8-sig") as f:
                if line := f.read().strip():
                    return line
        except (OSError, ValueError):
            pass


def folder():
    said = os.environ.get("UNIVERSAL_CONTROL") or _written()
    places = [said] if said else PLACES
    for place in places:
        if os.path.isfile(os.path.join(place, "station-control", "station_control", "heaters", "otc9600.py")):
            return os.path.join(os.path.abspath(place), "station-control")
    raise ImportError("This window reaches its heater through universal-control, and that is not on this PC, or too old. Looked in: " + ", ".join(places)
                      + ". Get the right branch of it (git switch), or write its folder into TempControl/universal_control.txt, one line.")


def heater():
    sys.path.insert(0, folder())
    from station_control import heaters as there
    if there.API != NEEDS:
        raise ImportError(f"{there.__file__} has version {there.API}, this window needs {NEEDS}. Update both together.")
    return importlib.import_module("station_control.heaters.otc9600")


try:
    sys.modules[__name__] = heater()
except ImportError as e:
    if sys.stderr is None:                     # started without a console: else nobody would see why no window comes
        from tkinter import messagebox
        messagebox.showerror("Temperature window", str(e))
    raise
