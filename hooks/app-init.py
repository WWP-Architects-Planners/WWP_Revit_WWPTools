# -*- coding: utf-8 -*-
# import pyrevit libraries
import os
import clr
from pyrevit import forms, script
from WWP_msgUtils import *

# Let a WWPTools app window that is already open find this Revit session.
try:
	import WWP_app
	WWP_app.start_bridge(__revit__)
except Exception:
	pass

# ---------------------------------------------------------------------------
# Usage reports. pyRevit writes every tool run to a file of its session - this is
# the only mechanism that catches IExternalCommand pyRevit buttons. On each startup
# the runs of the previous sessions go on the waiting list of WWP_telemetry.
# ---------------------------------------------------------------------------
try:
	import WWP_telemetry
	from pyrevit import telemetry as _pyrvit_tel
	from pyrevit.userconfig import user_config as _pyr_cfg
	from pyrevit.loader import sessioninfo as _pyr_si

	_wwp_dir = WWP_telemetry.FOLDER
	if not os.path.isdir(_wwp_dir):
		os.makedirs(_wwp_dir)

	# Enable Script Telemetry in config (persists for all future sessions)
	if not _pyr_cfg.telemetry_status or not _pyr_cfg.telemetry_file_dir:
		_pyr_cfg.telemetry_status   = True
		_pyr_cfg.telemetry_file_dir = _wwp_dir
		_pyr_cfg.save_changes()

	# Also wire up the current session's telemetry file path immediately
	# so this session's runs are captured (not just future ones)
	try:
		from pyrevit import PYREVIT_FILE_PREFIX
		_sid = _pyr_si.get_session_uuid()
		_tel_filename = "{}_{}_telemetry.json".format(PYREVIT_FILE_PREFIX, _sid)
		_tel_filepath = os.path.join(_wwp_dir, _tel_filename)
		if not os.path.isfile(_tel_filepath):
			with open(_tel_filepath, "w") as _tf:
				_tf.write("[]")
		_pyrvit_tel.set_telemetry_state(True)
		_pyrvit_tel.set_telemetry_file_dir(_wwp_dir)
		_pyrvit_tel.set_telemetry_file_path(_tel_filepath)
	except BaseException:
		pass

	WWP_telemetry.queue_finished_sessions(_pyrvit_tel.get_telemetry_file_path())
except BaseException:
	pass

# Sends the waiting list too. Revit waits for this: about 6 seconds at most.
try:
	import WWP_telemetry
	WWP_telemetry.track_app_init()
except Exception:
	pass

# check if notifications are disabled
if msgUtils_muted():
	script.exit()

# Get icon file (doesn't work)
# curPath = script.get_script_path()
# remPath = curPath.split('WWPTools.tab')[0]
# icoFile = remPath + r'bin\Graphics\ico256_WWP.ico'

# Display the message to the user
icon_path = os.path.normpath(os.path.join(os.path.dirname(__file__), "..", "lib", "WWPtools-logo.png"))
toolbar_title = "WWP_Tool"
toolbar_msg = "Toolbar has been loaded!"

# ----------------------------------------------------
# Update check (GitHub latest release via WWP_update_service)
# ----------------------------------------------------
try:
	import WWP_update_service as _update_svc
	_pending_release, _is_latest = _update_svc.check_in_background()
	_ver_text = _update_svc.installed_version_text()
	if _pending_release:
		toolbar_msg = "Toolbar loaded. Your version ({}) is outdated.".format(_ver_text)
		_update_svc.show_update_prompt(_pending_release, offer_skip=True)
	elif _ver_text != "unknown":
		# Most days nothing is asked: then say the version only, not that it is the latest.
		toolbar_msg = "Toolbar loaded. {} ({})".format(
			"You are running the latest version" if _is_latest else "WWPTools", _ver_text)
except Exception:
	pass

try:
	if os.path.exists(icon_path):
		forms.toaster.send_toast(
			toolbar_msg,
			title=toolbar_title,
			appid="WWP Architects + Planners",
			icon=icon_path,
			click=None,
			actions=None,
		)
	else:
		forms.toast(
			toolbar_msg,
			toolbar_title,
			appid="WWP Architects + Planners",
			actions=None,
		)
except Exception:
	pass
