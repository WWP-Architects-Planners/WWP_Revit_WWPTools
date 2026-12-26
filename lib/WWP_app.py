#! python3
"""Opens a tool in the WWPTools app: a program of its own, so Revit stays free while the tool is open.

The app is not part of the extension (it is large). WWPTools.App.json names the version this extension
needs, where to download it and its SHA-256; the first use installs it under
%LOCALAPPDATA%\\WWPTools\\App\\<version>. A working copy of the repository uses its own Release build.
"""
import json
import os
import shutil
import tempfile
import traceback

EXE_NAME = "WWPTools.App.exe"
LIB_DIR = os.path.dirname(os.path.abspath(__file__))
MANIFEST = os.path.join(LIB_DIR, "WWPTools.App.json")
BUILD_OUTPUT = os.path.join("WWPTools.App", "bin", "Release", "net10.0-windows10.0.19041.0", "win-x64")


def read_manifest(path=MANIFEST):
    with open(path, "r") as f:
        return json.load(f)


def install_root():
    return os.path.join(os.environ["LOCALAPPDATA"], "WWPTools", "App")


def find_app(manifest, repo_dir=None):
    """The program to start, or None when it still has to be downloaded."""
    override = os.environ.get("WWPTOOLS_APP_EXE")
    if override and os.path.isfile(override):
        return override
    repo_dir = repo_dir or os.path.dirname(os.path.dirname(LIB_DIR))
    built = os.path.join(repo_dir, BUILD_OUTPUT, EXE_NAME)
    if os.path.exists(os.path.join(repo_dir, ".git")) and os.path.isfile(built):
        return built
    installed = os.path.join(install_root(), manifest["version"], EXE_NAME)
    return installed if os.path.isfile(installed) else None


def _dll(uiapp):
    new = int(str(uiapp.Application.VersionNumber)) >= 2025
    path = os.path.join(LIB_DIR, "WWPTools.WpfUI.net8.0-windows.dll" if new else "WWPTools.WpfUI.net48.dll")
    import ctypes
    if path.startswith("\\\\") or ctypes.windll.kernel32.GetDriveTypeW(os.path.splitdrive(path)[0] + "\\") == 4:
        # .NET Framework refuses to load from a network drive.
        folder = os.path.join(tempfile.gettempdir(), "WWPTools.WpfUI")
        if not os.path.isdir(folder):
            os.makedirs(folder)
        local = os.path.join(folder, os.path.basename(path))
        if not os.path.isfile(local) or os.path.getmtime(local) < os.path.getmtime(path):
            shutil.copy2(path, local)
        path = local
    return path


def _host(uiapp):
    """The bridge in Revit. Each Python engine loads its own copy of the DLL, and only one of them may serve
    the app, so the copy that is running already comes first."""
    from System import AppDomain
    from System.Reflection import Assembly, BindingFlags
    hidden = BindingFlags.NonPublic | BindingFlags.Static
    found = []
    for assembly in AppDomain.CurrentDomain.GetAssemblies():
        if assembly.GetName().Name == "WWPTools.WpfUI":
            host = assembly.GetType("WWPTools.WpfUI.ToolHost")
            if host is not None:
                server = host.GetField("_server", hidden)
                if server is not None and server.GetValue(None) is not None:
                    return host
                found.append(host)
    if found:
        return found[0]
    return Assembly.LoadFrom(_dll(uiapp)).GetType("WWPTools.WpfUI.ToolHost")


def _call(host, name, *values):
    from System import Array, Object
    method = host.GetMethod(name) if host is not None else None
    if method is None:
        return False
    method.Invoke(None, Array[Object](list(values)))
    return True


def say(title, message, detail=""):
    from Autodesk.Revit.UI import TaskDialog
    dialog = TaskDialog(title)
    dialog.TitleAutoPrefix = False
    dialog.MainInstruction = message
    if detail:
        dialog.ExpandedContent = detail
    dialog.Show()


def open_tool(uiapp, tool, title):
    """Called by a ribbon button. Never raises: an error is shown."""
    try:
        import clr
        clr.AddReference("RevitAPIUI")
        manifest = read_manifest()
        exe = find_app(manifest)
        if exe is not None:
            done = _call(_host(uiapp), "OpenTool", uiapp, tool, exe)
        elif manifest.get("url"):
            done = _call(_host(uiapp), "Download", uiapp, tool, title, manifest["version"], manifest["url"],
                         manifest["sha256"], install_root())
        else:
            say(title, "The WWPTools app has not been released yet. Use the older buttons for now.")
            return
        if not done:
            say(title, "WWPTools was updated. Restart Revit once to use {}.".format(title))
    except Exception as error:
        say(title, "{} could not be opened.".format(title), "{}\n\n{}".format(error, traceback.format_exc()))


def start_bridge(uiapp):
    """At Revit start-up: lets an app window that is already open connect by itself."""
    _call(_host(uiapp), "Start", uiapp)
