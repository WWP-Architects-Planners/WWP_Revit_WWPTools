#! python3
"""Installs or updates the QGIS script that makes the files for QuickOSM Urban."""
import os
import traceback

from WWP_app import say
from WWP_qgis_install import TOOL_NAME, install_everywhere

TITLE = "Install QGIS Exporter"
SOURCE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "qgis", "ExportQuickOSMUrban.py")

try:
    done = install_everywhere(SOURCE)
    if not done:
        say(TITLE, "QGIS was not found on this PC. Install QGIS, open it once, and click this button again.")
    else:
        lines = ["{}: {}".format(name, what) for name, what, _folder in done]
        say(TITLE, 'The exporter is ready. In QGIS, open Processing Toolbox and search for "{}".\n\n{}\n\n'
            "Restart QGIS if it is open now.".format(TOOL_NAME, "\n".join(lines)),
            "\n".join(folder for _name, _what, folder in done))
except Exception as error:
    say(TITLE, "The exporter was not installed. {}".format(error), traceback.format_exc())
