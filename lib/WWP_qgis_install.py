#! python3
"""Copies the QuickOSM Urban exporter into the QGIS profiles of this user. No Revit in here."""
import glob
import os
import shutil

TOOL_NAME = "Export QuickOSM Urban for Revit"
CONTRACT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "WWP_urban_contract.py")


def profiles(appdata=None):
    """Every profile of QGIS 3 and later."""
    root = os.path.join(appdata or os.environ["APPDATA"], "QGIS")
    return sorted(p for p in glob.glob(os.path.join(root, "QGIS*", "profiles", "*")) if os.path.isdir(p))


def _same(one, two):
    if not os.path.isfile(two):
        return False
    with open(one, "rb") as a, open(two, "rb") as b:
        return a.read() == b.read()


def install(source, folder):
    """Returns what happened: installed, updated or up to date."""
    pairs = [(source, os.path.join(folder, os.path.basename(source))),
             (CONTRACT, os.path.join(folder, "wwp_urban", os.path.basename(CONTRACT)))]
    if all(_same(a, b) for a, b in pairs):
        return "up to date"
    there = os.path.isfile(pairs[0][1])
    os.makedirs(os.path.join(folder, "wwp_urban"), exist_ok=True)
    for a, b in pairs:
        shutil.copyfile(a, b)
    return "updated" if there else "installed"


def install_everywhere(source, appdata=None):
    done = []
    for profile in profiles(appdata):
        folder = os.path.join(profile, "processing", "scripts")
        program = os.path.basename(os.path.dirname(os.path.dirname(profile)))
        done.append(("{}, profile {}".format(program, os.path.basename(profile)), install(source, folder), folder))
    return done
