"""Choices made in the WWPTools app's Context Builder window, handed to the import scripts in Revit."""
import io
import json
import os
import time

FILE_NAME = "ContextBuilder.job.json"
RESULT_NAME = "ContextBuilder.result.json"
# Revit starts the script straight after the app wrote the file. Anything older was left behind.
MAX_AGE_SECONDS = 600
NO_HEIGHTS = "There is no ground: its heights could not be downloaded. Try again later, or switch the ground off."
NO_TOPOSOLID = "There is no ground: this model has no toposolid type. Toposolids need Revit 2024 or newer."


def job_path():
    root = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Roaming")
    return os.path.join(root, "pyRevit", "WWPTools", FILE_NAME)


# pyRevit keeps modules between two runs, so every run starts with take_job.
_running = {"app": False, "told": False}


def from_app():
    """The app started this import: no window in Revit, the app shows what happened."""
    return _running["app"]


def tell_app(ok=True, text="", counts=None, failures=None, stopped=False, details=(), replaced=0, stayed=0):
    """Leaves the result for the app. False when the app did not start this import, so the script has to show it."""
    if not _running["app"]:
        return False
    failures = failures or []
    result = {
        "Ok": bool(ok),
        "Stopped": bool(stopped),
        "Text": text,
        "Counts": dict(counts or {}),
        "Failed": len(failures),
        "Failures": list(details) + ["{}: {}".format(f.get("id"), f.get("reason")) for f in failures],
        "Replaced": replaced,
        "Stayed": stayed,
    }
    path = os.path.join(os.path.dirname(job_path()), RESULT_NAME)
    with io.open(path, "wb") as stream:
        stream.write(json.dumps(result).encode("ascii"))
    _running["told"] = True
    return True


def close_job():
    """The end of the script. The app must not wait for an import that was stopped on the way."""
    if _running["app"] and not _running["told"]:
        tell_app(ok=False, text="The import was stopped. Nothing was added.", stopped=True)
    _running["app"] = False


def take_job(script, document_title):
    """The inputs for this script and model in the form its own window returns, or None. Used only once."""
    _running["app"] = _running["told"] = False
    path = job_path()
    if not os.path.isfile(path):
        return None
    # The app waits from here on, also when the job turns out to be useless.
    _running["app"] = True
    try:
        age = time.time() - os.path.getmtime(path)
        with io.open(path, "r", encoding="utf-8") as stream:
            job = json.load(stream)
    finally:
        os.remove(path)
    if age > MAX_AGE_SECONDS or job.get("Script") != script or job.get("DocumentTitle") != document_title:
        tell_app(ok=False, text="Another model is active in Revit, or the choices are too old. Press Build again.", stopped=True)
        _running["app"] = False
        return None
    label = job.get("Label") or ""
    return {
        "ok": True,
        "mode": "run",
        "address": label,
        "location_label": label,
        "location": (float(job["Latitude"]), float(job["Longitude"])),
        "radius_m": float(job["Radius"]),
        "dense_area_m": float(job.get("DenseArea") or 0.0),
        "fast_mode": bool(job.get("Fast")),
        "layers": dict((name, bool(on)) for name, on in (job.get("Layers") or {}).items()),
        "earlier": job.get("Earlier") or {},
    }


def _others(doc, DB, ids):
    """Whether something else would go with these elements: what stands on them, or a part of the ground that is still wanted."""
    from System.Collections.Generic import List
    ours = set(ids)
    trial = DB.SubTransaction(doc)
    trial.Start()
    try:
        gone = list(doc.Delete(List[DB.ElementId](ids)))
    except Exception:
        return True  # Revit does not let them go
    finally:
        trial.RollBack()
    return any(isinstance(doc.GetElement(i), (DB.HostObject, DB.FamilyInstance, DB.Architecture.Railing)) for i in gone if i not in ours)


def _free(doc, DB, ids):
    if not ids or not _others(doc, DB, ids):
        return ids
    if len(ids) == 1:
        return []
    half = len(ids) // 2
    return _free(doc, DB, ids[:half]) + _free(doc, DB, ids[half:])


def remove_earlier(doc, DB, earlier, counts, failures):
    """Deletes what an earlier import made ({kind: [element id]}), once its successor is there. Returns how many went and stayed."""
    if not earlier:
        return 0, 0
    from System import Int64
    from System.Collections.Generic import List
    failed = set(f.get("id") for f in failures)
    replaced = stayed = 0
    # The ground comes last: the roads on it are parts of it.
    for kinds in ([k for k in sorted(earlier) if k != "terrain"], ["terrain"]):
        ids = []
        for kind, value in [(k, v) for k in kinds for v in earlier.get(k) or []]:
            try:
                element = doc.GetElement(DB.ElementId(Int64(value)))
            except Exception:
                element = doc.GetElement(DB.ElementId(int(value)))  # Revit 2023 and older
            if element is None:
                continue
            comment = element.get_Parameter(DB.BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
            parts = ((comment.AsString() if comment is not None else None) or "").split(" | ")
            if counts.get(kind) and parts[0].endswith("Context Builder") and not failed.intersection(parts) and element.GroupId == DB.ElementId.InvalidElementId:
                ids.append(element.Id)
            else:
                stayed += 1
        free = _free(doc, DB, ids)
        if free:
            doc.Delete(List[DB.ElementId](free))
        replaced += len(free)
        stayed += len(ids) - len(free)
    return replaced, stayed
