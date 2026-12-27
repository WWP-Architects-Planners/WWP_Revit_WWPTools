# -*- coding: utf-8 -*-
"""WWP_telemetry.py - Per-script usage logging to Neon Postgres via Vercel endpoint."""
import glob
import io
import json
import os
import shutil
import socket
import threading
import time
import traceback

try:
    from urllib.request import urlopen, Request
except ImportError:
    from urllib2 import urlopen, Request  # type: ignore

from WWP_versioning import get_installed_version


_APP_NAME = "WWPTools"
_APPDATA = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Roaming")

_ENDPOINT = "https://wwp-revit-wwp-tools-logger.vercel.app/api/addin-config?key=c5ce6b85-9619-4b24-8db5-6c133534b9f0"

_ERROR_REPORT_ENDPOINT = "https://error-report-service.vercel.app/api/report-error?key=8a89afa51c328e98d5e0a056719408aa9d7784f2b6d64c77"


FOLDER          = os.path.join(_APPDATA, "pyRevit", _APP_NAME)
_PENDING_PATH   = os.path.join(FOLDER, "pending_script_logs.jsonl")
_REPORTS_PATH   = os.path.join(FOLDER, "pending_error_reports.jsonl")
_LOCAL_LOG_PATH = os.path.join(FOLDER, "script_log.jsonl")
_PREFS_PATH     = os.path.join(FOLDER, "user_prefs.json")

_LOCAL_LOG_MAX_LINES = 2000
_PENDING_MAX_LINES   = 500

# Revit stands still while records are sent, so all of them together get this long.
_SEND_SECONDS = 6

_user_pref_enabled = None  # None = not yet read from disk
_prefs_lock = threading.Lock()


def is_telemetry_enabled():
    """Returns the user's opt-in preference (default True). Cached after first read."""
    global _user_pref_enabled
    with _prefs_lock:
        if _user_pref_enabled is None:
            try:
                with open(_PREFS_PATH, "r") as f:
                    _user_pref_enabled = bool(json.load(f).get("telemetry_enabled", True))
            except Exception:
                _user_pref_enabled = True
        return _user_pref_enabled


def set_telemetry_enabled(value):
    """Persist the user's opt-in preference and update the in-memory cache."""
    global _user_pref_enabled
    try:
        folder = os.path.dirname(_PREFS_PATH)
        if folder and not os.path.isdir(folder):
            os.makedirs(folder)
        prefs = {}
        try:
            with open(_PREFS_PATH, "r") as f:
                prefs = json.load(f)
        except Exception:
            pass
        prefs["telemetry_enabled"] = bool(value)
        with open(_PREFS_PATH, "w") as f:
            json.dump(prefs, f)
    except Exception:
        pass
    with _prefs_lock:
        _user_pref_enabled = bool(value)


def _revit_version():
    try:
        return str(__revit__.Application.VersionNumber)  # type: ignore
    except Exception:
        return None


def _revit_username():
    try:
        name = str(__revit__.Application.Username or "").strip()  # type: ignore
        if name:
            return name
    except Exception:
        pass
    return os.environ.get("USERNAME") or os.environ.get("USER")


def _pyrevit_version():
    try:
        from pyrevit import version as pv
        return str(pv)
    except Exception:
        return None


def _session_id():
    try:
        from pyrevit.loader import sessioninfo
        return str(sessioninfo.get_session_uuid())
    except Exception:
        return None


def _revit_document_name():
    try:
        doc = __revit__.ActiveUIDocument.Document  # type: ignore
        return str(doc.Title or "").strip() or None
    except Exception:
        return None


def _format_details_md(script_name, event_type, success, user_name, machine_name,
                        revit_ver, pyrevit_ver, wwptools_ver, document_name,
                        duration_ms, error_msg):
    status = u"[OK] Success" if success else u"[FAILED] Failed"
    lines = [
        u"**Script:** {}".format(script_name or ""),
        u"**Event:** {}".format(event_type or "tool_use"),
        u"**Status:** {}".format(status),
        u"**User:** {} @ {}".format(user_name or "", machine_name or ""),
        u"**Revit:** {} - **pyRevit:** {} - **WWPTools:** {}".format(
            revit_ver or "", pyrevit_ver or "", wwptools_ver or ""),
        u"**Document:** {}".format(document_name or ""),
        u"**Duration:** {} ms".format(int(duration_ms or 0)),
    ]
    if error_msg:
        lines.append(u"**Error:**\n```\n{}\n```".format(str(error_msg)[:500]))
    return u"  \n".join(lines)


def _get_hostname():
    try:
        return socket.gethostname()
    except Exception:
        return None


def _read_lines(path):
    if not os.path.exists(path):
        return []
    with io.open(path, "r", encoding="utf-8", errors="replace") as f:
        return f.readlines()


def _write_lines(path, lines):
    with io.open(path, "w", encoding="utf-8") as f:
        f.writelines(lines)


def _append(path, records, max_lines):
    """Adds one line per record and drops the oldest lines beyond max_lines."""
    try:
        if not os.path.isdir(FOLDER):
            os.makedirs(FOLDER)
        with io.open(path, "a", encoding="utf-8") as f:
            for record in records:
                f.write(json.dumps(record, ensure_ascii=False) + u"\n")
        lines = _read_lines(path)
        if len(lines) > max_lines:
            _write_lines(path, lines[-max_lines:])
    except Exception:
        pass


def _post(url, record, seconds):
    data = json.dumps(record, ensure_ascii=False).encode("utf-8")
    req = Request(url, data=data, headers={"Content-Type": "application/json"})
    req.get_method = lambda: "POST"
    urlopen(req, timeout=seconds)


def _refused(error):
    """True when the server says that the record itself is wrong: sending it again does not help.
    407, 408 and 429 are about the proxy, the time and the number of calls."""
    code = getattr(error, "code", None) or 0
    return 400 <= code < 500 and code not in (407, 408, 429)


def _send_waiting():
    """Sends what waits. The two lists go to two servers, and one can be down: neither waits for the other.
    Threads, because IronPython forgets the time limit of urlopen while it connects: behind a firewall Revit would
    stand still for a minute. A call that takes too long ends by itself later, and its record stays on the list."""
    stop = time.time() + _SEND_SECONDS
    senders = []
    for path, url in ((_REPORTS_PATH, _ERROR_REPORT_ENDPOINT), (_PENDING_PATH, _ENDPOINT)):
        sender = threading.Thread(target=_send_list, args=(path, url, stop))
        sender.daemon = True
        sender.start()
        senders.append(sender)
    for sender in senders:
        sender.join(max(0, stop - time.time()))


def _send_list(path, url, stop):
    """Oldest first. The first failed send ends the list; the rest waits for the next time."""
    try:
        lines = _read_lines(path)
        while lines:
            seconds = stop - time.time()
            if seconds < 1:
                break  # too short for an answer, and without one the record would be sent again
            line = lines[0]
            try:
                record = json.loads(line)
            except ValueError:
                record = None  # cut off when it was written, so it can never be sent
            try:
                if record:
                    _post(url, record, seconds)
            except Exception as error:
                if not _refused(error):
                    break
            # Off the list at once, so nothing is sent twice. Read again: another Revit may have added to it.
            lines = _read_lines(path)
            if line in lines:
                lines.remove(line)
                _write_lines(path, lines)
    except Exception:
        pass  # an error that leaves a thread can end Revit


def _fire(script_name, script_type="python", event_type="tool_use", success=True,
          duration_ms=0, error_msg=None, project_number=None):
    if not is_telemetry_enabled():
        return
    user_name     = _revit_username()
    machine_name  = _get_hostname()
    revit_ver     = _revit_version()
    pyrevit_ver   = _pyrevit_version()
    wwptools_ver  = get_installed_version()
    document_name = _revit_document_name()
    entry = {
        "user_name":       user_name,
        "machine_name":    machine_name,
        "script_name":     script_name,
        "script_type":     script_type,
        "revit_version":   revit_ver,
        "project_number":  project_number,
        "duration_ms":     int(duration_ms or 0),
        "success":         bool(success),
        "error_msg":       error_msg,
        "session_id":      _session_id(),
        "event_type":      event_type,
        "pyrevit_version": pyrevit_ver,
        "wwptools_version": wwptools_ver,
        "document_name":   document_name,
        "details":         _format_details_md(
            script_name, event_type, success, user_name, machine_name,
            revit_ver, pyrevit_ver, wwptools_ver, document_name,
            duration_ms, error_msg,
        ),
    }
    _append(_LOCAL_LOG_PATH, [entry], _LOCAL_LOG_MAX_LINES)
    _append(_PENDING_PATH, [entry], _PENDING_MAX_LINES)
    _send_waiting()


def _session_entry(run):
    """One tool run as pyRevit writes it, as a record of ours."""
    success       = int(run.get("resultcode") or 0) == 0
    error_msg     = str((run.get("trace") or {}).get("message", "") or "").strip() or None
    script_name   = str(run.get("commandname", ""))
    user_name     = str(run.get("username", ""))
    machine_name  = _get_hostname()
    revit_ver     = str(run.get("revit", ""))
    pyrevit_ver   = str(run.get("pyrevit", "") or "")
    # The version of today: pyRevit does not write down which one that session had.
    wwptools_ver  = get_installed_version()
    document_name = str(run.get("docname", "") or "")
    event_type    = "tool_use" if success else "error"
    return {
        "logged_at":        str(run.get("exec_timestamp", "") or run.get("timestamp", "")),
        "user_name":        user_name,
        "machine_name":     machine_name,
        "script_name":      script_name,
        "script_type":      "python",
        "revit_version":    revit_ver,
        "success":          success,
        "error_msg":        error_msg,
        "document_name":    document_name,
        "session_id":       str(run.get("sessionid", "") or ""),
        "event_type":       event_type,
        "pyrevit_version":  pyrevit_ver,
        "wwptools_version": wwptools_ver,
        "details":          _format_details_md(
            script_name, event_type, success, user_name, machine_name,
            revit_ver, pyrevit_ver, wwptools_ver, document_name, 0, error_msg,
        ),
    }


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def track_use(script_name, success=True, duration_ms=0, error_msg=None, project_number=None):
    """Log a single script execution. Call at the end of every script."""
    try:
        _fire(script_name, script_type="python", event_type="tool_use",
              success=success, duration_ms=duration_ms,
              error_msg=error_msg, project_number=project_number)
    except Exception:
        pass


def queue_finished_sessions(current_file):
    """Puts the tool runs of earlier sessions on the waiting list. pyRevit writes one file per session."""
    done_folder = os.path.join(FOLDER, "_processed_telemetry")
    if not os.path.isdir(done_folder):
        os.makedirs(done_folder)
    reported = set()
    for path in glob.glob(os.path.join(FOLDER, "*_telemetry.json")):
        if os.path.normpath(path) == os.path.normpath(current_file or ""):
            continue
        try:
            # Moved first: a file that stays is read, and sent, again at every start.
            done = os.path.join(done_folder, os.path.basename(path))
            shutil.move(path, done)
            data = json.loads(u"".join(_read_lines(done)))
            runs = data.get("value", []) if isinstance(data, dict) else (data or [])
            entries = [_session_entry(run) for run in runs
                       if str(run.get("commandextension", "") or "").lower() == "wwp_revit_wwptools"]
            _append(_LOCAL_LOG_PATH, entries, _LOCAL_LOG_MAX_LINES)
            if not is_telemetry_enabled():
                continue
            _append(_PENDING_PATH, entries, _PENDING_MAX_LINES)
            for entry in entries:
                signature = (entry["script_name"], entry["error_msg"])
                if entry["event_type"] == "error" and entry["error_msg"] and signature not in reported:
                    reported.add(signature)
                    report = dict((key, entry[key]) for key in (
                        "script_name", "error_msg", "user_name", "revit_version", "details"))
                    _append(_REPORTS_PATH, [report], _PENDING_MAX_LINES)
        except Exception as error:
            with io.open(os.path.join(FOLDER, "telemetry_debug.txt"), "a", encoding="utf-8") as f:
                f.write(u"FILE: {}\nERROR: {}\n{}\n---\n".format(path, error, traceback.format_exc()))


def track_app_init():
    """Log a session-start entry and send it with everything that still waits."""
    try:
        _fire("app-init", script_type="python", event_type="app_init")
    except Exception:
        pass
