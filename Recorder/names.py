"""
Whose recording it is: flake, project and device, in the form that the pickup
program (wanglabq/auto-transfer, align/recording.py and record/stack.py) writes
and reads. Change it there too, or its stack records do not find the names.
"""
import os
import re

FILE = "names.json"              # in the recording's folder
KEYS = ("project", "device", "flake", "flake_photo", "on_the_stamp", "device_folder", "device_step")
LONGEST = 80                     # a longer folder name is cut
WHAT = "manual pickup"           # the pickup program writes "auto pickup" here

NAME = re.compile(r"[A-Za-z0-9][A-Za-z0-9_-]*")
FLAKE = re.compile(r"(?<![\d-])(?:\d{6}(?:\d\d)?_[A-Za-z][A-Za-z0-9]*_[A-Za-z0-9]+_\d{3}_F\d{2,}(?!\d)"
                   r"|\d\d-\d\d-\d\d_\S+?_Flake\d+)", re.I)
STEP = re.compile(r"\d\d[A-Za-z][A-Za-z0-9]*")
STATUS = re.compile(r"_(Dead|Broken|Shorted|Leaky|NoContact)$")


def flake_of(photo):
    """The flake that the name of an Owl photo tells."""
    name = os.path.basename(photo)
    found = FLAKE.search(name)
    return found[0] if found else os.path.splitext(name)[0].split("_M")[0]


def device_of(path):
    """(project, device, device folder, step) from the folder of a device or of one of its steps.
    The project is empty if the folder is not under Collab_Projects. ValueError: no device's folder."""
    path = os.path.normpath(path)
    folder, step = os.path.split(path)
    if not STEP.fullmatch(step):
        folder, step = path, ""
    device = STATUS.sub("", os.path.basename(folder))
    found = re.search(r"[\\/]Collab_Projects[\\/]+([^\\/]+)", folder, re.I)
    project = found[1] if found and NAME.fullmatch(found[1]) else ""
    if not NAME.fullmatch(device) or device in (project, "Collab_Projects"):
        raise ValueError(f"{device or path} is not the folder of a device.")
    return project, device, folder, step


def title(what, names):
    """The name of the recording's folder: what, flake, project, device. If that is too long, a name is
    left out as a whole, the project first: names.json has all of them."""
    flake, project, device = (names.get(k, "") for k in ("flake", "project", "device"))
    short = what[:max(0, LONGEST - len(flake) - 1)].strip()
    for parts in ((what, flake, project, device), (what, flake, device), (what, flake), (short, flake)):
        text = " ".join(p for p in parts if p)
        if len(text) <= LONGEST:
            break
    return text


def line(names):
    """All of them in one line, for inputs.csv."""
    return "Names: " + ", ".join(f"{k} {', '.join(v) if isinstance(v, list) else v}" for k, v in names.items() if v)
