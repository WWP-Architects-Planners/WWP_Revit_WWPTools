__context__ = "zero-doc"

import os
import shutil
import subprocess
import sys
import tempfile
import traceback

from pyrevit import script  # type: ignore
from pyrevit.coreutils import git as pygit  # type: ignore


script_dir = os.path.dirname(__file__)


def _find_extension_root(start_dir):
    path = os.path.abspath(start_dir)
    while path and path != os.path.dirname(path):
        if path.lower().endswith(".extension"):
            return path
        path = os.path.dirname(path)
    return os.path.abspath(os.path.join(start_dir, "..", "..", ".."))


EXTENSION_ROOT = _find_extension_root(script_dir)
MANUAL_GENERATE_UPDATER = bool(globals().get("MANUAL_GENERATE_UPDATER", False))
FORCE_GENERATE_UPDATER = bool(globals().get("FORCE_GENERATE_UPDATER", False))

lib_path = os.path.abspath(os.path.join(EXTENSION_ROOT, "lib"))
if lib_path not in sys.path:
    sys.path.insert(0, lib_path)


TITLE = "Update WWPTools"
RELEASES_URL = "https://github.com/WWP-Architects-Planners/WWP_Revit_WWPTools/releases/latest"
REPO_URL = "https://github.com/WWP-Architects-Planners/WWP_Revit_WWPTools.git"
DEFAULT_UPDATE_BRANCH = "main"

# Windows process-creation flags (safe fallback for IronPython)
_DETACHED_PROCESS         = getattr(subprocess, "DETACHED_PROCESS",         0x00000008)
_CREATE_NEW_PROCESS_GROUP = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200)
_CREATE_NEW_CONSOLE       = 0x00000010  # opens a visible console window for the child process


def _revit_ui():
    try:
        import clr  # type: ignore
        clr.AddReference("RevitAPIUI")
        from Autodesk.Revit import UI  # type: ignore
        return UI
    except Exception:
        return None


def _alert(message, title=TITLE):
    text = "" if message is None else str(message)
    caption = "" if title is None else str(title)
    UI = _revit_ui()
    if UI is not None:
        try:
            UI.TaskDialog.Show(caption or TITLE, text)
            return
        except Exception:
            pass
    try:
        from pyrevit import forms  # type: ignore
        forms.alert(text, title=caption or TITLE)
    except Exception:
        raise Exception(text)


def _extension_root():
    return os.path.normpath(EXTENSION_ROOT)


def _discover_repo(extension_root):
    try:
        repo_path = pygit.libgit.Repository.Discover(extension_root)
    except Exception:
        return None
    if not repo_path:
        return None
    try:
        return pygit.get_repo(repo_path)
    except Exception:
        return None


def _git_cli_available():
    try:
        completed = subprocess.Popen(
            ["git", "--version"],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            shell=False,
        )
        completed.communicate()
        return completed.returncode == 0
    except Exception:
        return False


def _git_output(repo_root, args):
    completed = subprocess.Popen(
        ["git", "-C", repo_root] + list(args),
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        shell=False,
    )
    stdout, stderr = completed.communicate()
    if completed.returncode != 0:
        raise Exception((stderr or stdout or b"Git command failed.").decode("utf-8", "ignore").strip())
    return (stdout or b"").decode("utf-8", "ignore")


def _open_latest_release():
    script.open_url(RELEASES_URL)


# ---------------------------------------------------------------------------
# Deferred update (for DLL-locked updates that require Revit to be closed)
# ---------------------------------------------------------------------------

def _github_archive_url(repo_root, target_branch):
    """Derive the GitHub archive zip URL from the git remote, or fall back to RELEASES_URL."""
    raw = ""
    if _git_cli_available():
        try:
            raw = _git_output(repo_root, ["remote", "get-url", "origin"]).strip()
        except Exception:
            pass
    if not raw:
        base = RELEASES_URL.rsplit("/releases", 1)[0] if "/releases" in RELEASES_URL else None
        return "{}/archive/refs/heads/{}.zip".format(base, target_branch) if base else None
    url = raw.rstrip("/")
    if url.endswith(".git"):
        url = url[:-4]
    if url.startswith("git@github.com:"):
        url = "https://github.com/" + url[len("git@github.com:"):]
    return "{}/archive/refs/heads/{}.zip".format(url, target_branch)


def _zip_update_command(zip_url, folder):
    """The line of a .bat that puts the ZIP from GitHub in the place of the extension folder."""
    return (
        "powershell -NoProfile -ExecutionPolicy Bypass -Command \""
        "$ErrorActionPreference = 'Stop'; "
        # A Revit that was started from PowerShell 7 hands on its modules. Windows PowerShell cannot unpack with those.
        "$env:PSModulePath = Join-Path $PSHOME 'Modules'; "
        "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; "
        "$url = '{zip}'; "
        "$ext = '{ext}'; "
        "$tmpRoot = Join-Path $env:TEMP ('WWPTools_Update_' + [guid]::NewGuid().ToString('N')); "
        "$zipPath = Join-Path $tmpRoot 'wwptools.zip'; "
        "$extract = Join-Path $tmpRoot 'extract'; "
        "New-Item -ItemType Directory -Force -Path $tmpRoot,$extract | Out-Null; "
        "try {{ "
        "  Write-Host '  Downloading from GitHub...'; "
        "  Invoke-WebRequest -Uri $url -OutFile $zipPath; "
        "  Expand-Archive -LiteralPath $zipPath -DestinationPath $extract -Force; "
        "  $src = Get-ChildItem -LiteralPath $extract -Directory | Select-Object -First 1; "
        "  if (-not $src) {{ throw 'Downloaded ZIP did not contain a folder.' }}; "
        # The old folder steps aside and goes only when the new one is in place. pyRevit does not load this name.
        "  $parent = Split-Path $ext -Parent; "
        "  $old = Join-Path $parent ('WWPTools.old-' + (Get-Date -Format 'yyMMddHHmmss')); "
        "  if (Test-Path -LiteralPath $ext) {{ Rename-Item -LiteralPath $ext -NewName (Split-Path $old -Leaf) }}; "
        "  try {{ Move-Item -LiteralPath $src.FullName -Destination $ext }} catch {{ "
        "    if (Test-Path -LiteralPath $ext) {{ Remove-Item -LiteralPath $ext -Recurse -Force }}; "
        "    if (Test-Path -LiteralPath $old) {{ Rename-Item -LiteralPath $old -NewName (Split-Path $ext -Leaf) }}; "
        "    throw "
        "  }}; "
        "  Remove-Item -LiteralPath $old -Recurse -Force -ErrorAction SilentlyContinue; "
        "  Write-Host '  Extension folder replaced from GitHub ZIP.'; "
        "}} catch {{ "
        "  Write-Host ('  The update failed: ' + $_.Exception.Message); exit 1 "
        "}} finally {{ "
        "  if (Test-Path -LiteralPath $tmpRoot) {{ Remove-Item -LiteralPath $tmpRoot -Recurse -Force -ErrorAction SilentlyContinue }} "
        "}}\""
    ).format(zip=zip_url.replace("'", "''"), ext=folder.replace("'", "''"))


def _write_full_zip_update_bat(extension_root, target_branch):
    """Write a .bat that replaces the full extension folder from GitHub after Revit closes."""
    base_dir = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    out_dir = os.path.normpath(os.path.join(base_dir, "WWPTools", "PendingUpdates"))
    try:
        if not os.path.isdir(out_dir):
            os.makedirs(out_dir)
    except Exception:
        out_dir = tempfile.gettempdir()

    bat_path = os.path.normpath(os.path.join(out_dir, "UpdateWWPTools-Zip.bat"))
    extension_norm = os.path.normpath(extension_root)
    zip_url = _github_archive_url(extension_root, target_branch) or ""

    if not zip_url:
        return None

    lines = [
        "@echo off",
        "setlocal",
        "title WWPTools Update",
        "echo.",
        "echo  WWPTools Update",
        "echo  ================",
        "echo.",
        ":waitrevit",
        'tasklist /FI "IMAGENAME eq Revit.exe" 2>nul | find /I "Revit.exe" >nul 2>&1',
        "if not errorlevel 1 (",
        "  echo  Revit is still running.",
        "  echo.",
        "  echo  Close all Revit windows, then press any key to check again.",
        "  pause >nul",
        "  cls",
        "  echo.",
        "  echo  WWPTools Update",
        "  echo  ================",
        "  echo.",
        "  goto :waitrevit",
        ")",
        "echo  Revit has closed. Starting ZIP update...",
        "echo.",
        _zip_update_command(zip_url, extension_norm),
        "if errorlevel 1 goto :fail",
        "echo.",
        "echo  WWPTools updated successfully.",
        "echo  Start Revit to use the new version.",
        "echo.",
        "goto :done",
        "",
        ":fail",
        "echo.",
        "echo  Update FAILED. See the error above.",
        "echo.",
        "",
        ":done",
        "pause",
        "(goto) 2>nul & del /f /q \"%~f0\"",
    ]

    try:
        with open(bat_path, "w") as fh:
            fh.write("\r\n".join(lines) + "\r\n")
        return bat_path
    except Exception:
        return None


def _prepare_full_zip_update(extension_root, target_branch):
    bat_path = _write_full_zip_update_bat(extension_root, target_branch)
    if not bat_path:
        _alert(
            "Could not prepare the ZIP updater.\n\n"
            "Open the latest GitHub release and install WWPTools manually.",
            TITLE,
        )
        _open_latest_release()
        return

    launched = _launch_bat_in_console(bat_path)
    if launched:
        _alert(
            "A console window is now waiting for Revit to close.\n\n"
            "Close Revit - WWPTools will update from the latest GitHub ZIP automatically.\n\n"
            "Script location (if the window was blocked):\n"
            "{}".format(bat_path),
            TITLE,
        )
    else:
        _alert(
            "Close Revit, then double-click this update script:\n"
            "{}".format(bat_path),
            TITLE,
        )
        try:
            subprocess.Popen(
                ["explorer", "/select,", bat_path],
                shell=False,
                creationflags=_DETACHED_PROCESS | _CREATE_NEW_PROCESS_GROUP,
            )
        except Exception:
            pass


def _write_deferred_update_bat(repo_root, target_branch):
    """Write a self-contained .bat that applies the full update after Revit is closed.

    Primary path: uses git CLI (fetch + reset --hard + clean) - proper update, HEAD advances.
    Fallback (no git CLI): PowerShell downloads the GitHub archive zip and replaces the
    full extension folder.

    Returns the path to the written .bat, or None on failure.
    """
    base_dir = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    out_dir = os.path.normpath(os.path.join(base_dir, "WWPTools", "PendingUpdates"))
    try:
        if not os.path.isdir(out_dir):
            os.makedirs(out_dir)
    except Exception:
        out_dir = tempfile.gettempdir()

    bat_path = os.path.normpath(os.path.join(out_dir, "UpdateWWPTools.bat"))
    repo_norm = os.path.normpath(repo_root)
    remote    = "origin/{}".format(target_branch)
    zip_url   = _github_archive_url(repo_root, target_branch) or ""

    if zip_url:
        ps_fallback = _zip_update_command(zip_url, repo_norm)
    else:
        ps_fallback = (
            "echo  Cannot determine download URL."
            " Install Git from git-scm.com and re-run this script."
            " && goto :fail"
        )

    lines = [
        "@echo off",
        "setlocal",
        "title WWPTools Update",
        "echo.",
        "echo  WWPTools Update",
        "echo  ================",
        "echo.",
        ":: Wait for all Revit.exe processes to exit before updating",
        ":waitrevit",
        'tasklist /FI "IMAGENAME eq Revit.exe" 2>nul | find /I "Revit.exe" >nul 2>&1',
        "if not errorlevel 1 (",
        "  echo  Revit is still running.",
        "  echo.",
        "  echo  Close all Revit windows, then press any key to check again.",
        "  pause >nul",
        "  cls",
        "  echo.",
        "  echo  WWPTools Update",
        "  echo  ================",
        "  echo.",
        "  goto :waitrevit",
        ")",
        "echo  Revit has closed. Starting update...",
        "echo.",
        ":: Check whether git is available on PATH",
        "git --version >nul 2>&1",
        "if errorlevel 1 goto :nogit",
        "",
        ":: -- git path: full fetch + reset + clean --",
        "echo  Updating with git...",
        'git -C "{repo}" fetch origin {branch}'.format(repo=repo_norm, branch=target_branch),
        "if errorlevel 1 goto :fail",
        'git -C "{repo}" reset --hard {remote}'.format(repo=repo_norm, remote=remote),
        "if errorlevel 1 goto :fail",
        'git -C "{repo}" clean -ffdx'.format(repo=repo_norm),
        "if errorlevel 1 goto :fail",
        "goto :success",
        "",
        ":: -- no-git path: PowerShell zip download (full extension folder) --",
        ":nogit",
        "echo  Git not found on PATH. Using PowerShell ZIP download...",
        ps_fallback,
        "if errorlevel 1 goto :fail",
        "goto :success",
        "",
        ":success",
        "echo.",
        "echo  WWPTools updated successfully.",
        "echo  Start Revit to use the new version.",
        "echo.",
        "goto :done",
        "",
        ":fail",
        "echo.",
        "echo  Update FAILED. See the error above.",
        "echo.",
        "",
        ":done",
        "pause",
        "(goto) 2>nul & del /f /q \"%~f0\"",
    ]

    try:
        with open(bat_path, "w") as fh:
            fh.write("\r\n".join(lines) + "\r\n")
        return bat_path
    except Exception:
        return None


def _force_extension_path():
    appdata = os.environ.get("APPDATA") or ""
    if appdata:
        return os.path.normpath(
            os.path.join(appdata, "pyRevit", "Extensions", "WWP_Revit_WWPTools.extension")
        )
    return os.path.normpath(_extension_root())


def _force_pending_dir():
    base_dir = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    out_dir = os.path.normpath(os.path.join(base_dir, "WWPTools", "PendingUpdates"))
    try:
        if not os.path.isdir(out_dir):
            os.makedirs(out_dir)
    except Exception:
        out_dir = tempfile.gettempdir()
    return out_dir


def _force_temp_clone_path():
    return os.path.normpath(os.path.join(_force_pending_dir(), "ForceClone"))


def _write_text_file(path, text):
    with open(path, "w") as fh:
        fh.write(str(text or ""))


def _delete_file_if_exists(path):
    try:
        if path and os.path.exists(path):
            os.remove(path)
    except Exception:
        pass


def _prepare_force_git_clone(temp_clone, ready_file, fail_file, status_file):
    """Create a fresh git clone using pyRevit's bundled git support before Revit closes."""
    try:
        _write_text_file(status_file, "Downloading fresh WWPTools git clone from GitHub...")
        if os.path.exists(temp_clone):
            shutil.rmtree(temp_clone)
        pygit.git_clone(REPO_URL, temp_clone)
        _write_text_file(status_file, "Verifying prepared git clone...")
        if not os.path.isdir(os.path.join(temp_clone, ".git")):
            raise Exception("Prepared clone does not contain a .git folder.")
        _write_text_file(ready_file, "ready")
        _write_text_file(status_file, "Prepared clone is ready.")
        return temp_clone
    except Exception as clone_err:
        _write_text_file(fail_file, str(clone_err))
        _write_text_file(status_file, "Force Updater failed while preparing the clone.")
        raise


def _swap_folder_lines(new_folder, folder):
    """The lines of a .bat that put new_folder in the place of folder. When that fails, the old one is still there."""
    return [
        'set "old={parent}\\WWPTools.old-%RANDOM%"'.format(parent=os.path.dirname(folder)),
        'if exist "{ext}" move "{ext}" "%old%" >nul'.format(ext=folder),
        'if exist "{ext}" goto :fail'.format(ext=folder),
        'move "{new}" "{ext}" >nul'.format(new=new_folder, ext=folder),
        "if errorlevel 1 (",
        '  if exist "{ext}" rd /s /q "{ext}"'.format(ext=folder),
        '  if exist "%old%" move "%old%" "{ext}" >nul'.format(ext=folder),
        "  goto :fail",
        ")",
        'if exist "%old%" rd /s /q "%old%"',
    ]


def _write_force_git_update_bat(prepared_clone, ready_file, fail_file, status_file):
    """Write a .bat that puts the prepared git clone in the place of the installed extension."""
    out_dir = _force_pending_dir()
    bat_path = os.path.normpath(os.path.join(out_dir, "ForceUpdateWWPTools.bat"))
    ext_path = _force_extension_path()
    ext_parent = os.path.dirname(ext_path)
    temp_clone = os.path.normpath(prepared_clone)

    lines = [
        "@echo off",
        "setlocal",
        "title Force WWPTools Update",
        "echo.",
        "echo  Force WWPTools Update",
        "echo  =====================",
        "echo.",
        "echo  Preparing a fresh WWPTools git clone first.",
        "echo  Keep Revit open until this window says the clone is ready.",
        "echo.",
        "echo  Target extension folder:",
        'echo  "{ext}"'.format(ext=ext_path),
        "echo.",
        ":waitclone",
        "if exist \"{fail}\" (".format(fail=fail_file),
        "  echo.",
        "  echo  Force Updater failed while preparing the clone:",
        "  type \"{fail}\"".format(fail=fail_file),
        "  goto :fail",
        ")",
        "if not exist \"{ready}\" (".format(ready=ready_file),
        "  echo  Clone is not ready yet.",
        "  if exist \"{status}\" type \"{status}\"".format(status=status_file),
        "  echo.",
        "  echo  Waiting for pyRevit to finish downloading...",
        "  timeout /t 2 /nobreak >nul",
        "  cls",
        "  echo.",
        "  echo  Force WWPTools Update",
        "  echo  =====================",
        "  echo.",
        "  echo  Preparing a fresh WWPTools git clone first.",
        "  echo  Keep Revit open until this window says the clone is ready.",
        "  echo.",
        "  goto :waitclone",
        ")",
        "echo  Prepared clone is ready:",
        'echo  "{tmp}"'.format(tmp=temp_clone),
        "echo.",
        "echo  Now close all Revit windows, then press any key to continue.",
        "pause >nul",
        "echo.",
        ":waitrevit",
        'tasklist /FI "IMAGENAME eq Revit.exe" 2>nul | find /I "Revit.exe" >nul 2>&1',
        "if not errorlevel 1 (",
        "  echo  Revit is still running.",
        "  echo.",
        "  echo  Close all Revit windows, then press any key to check again.",
        "  pause >nul",
        "  cls",
        "  echo.",
        "  echo  Force WWPTools Update",
        "  echo  =====================",
        "  echo.",
        "  goto :waitrevit",
        ")",
        "echo  Revit has closed. Starting force update...",
        "echo.",
        "if not exist \"{tmp}\\.git\" (".format(tmp=temp_clone),
        "  echo  ERROR: Prepared git clone was not found.",
        "  echo.",
        "  echo  Run Force Updater again from Revit to regenerate it.",
        "  goto :fail",
        ")",
        "if not exist \"{parent}\" mkdir \"{parent}\"".format(parent=ext_parent),
        "echo  Installing fresh git clone...",
    ] + _swap_folder_lines(temp_clone, ext_path) + [
        "if not exist \"{ext}\\.git\" goto :fail".format(ext=ext_path),
        "echo  Cleaning up temporary files...",
        "if exist \"{tmp}\" rd /s /q \"{tmp}\"".format(tmp=temp_clone),
        "if exist \"{ready}\" del /f /q \"{ready}\"".format(ready=ready_file),
        "if exist \"{fail}\" del /f /q \"{fail}\"".format(fail=fail_file),
        "if exist \"{status}\" del /f /q \"{status}\"".format(status=status_file),
        "goto :success",
        "",
        ":success",
        "echo.",
        "echo  WWPTools was force-updated successfully.",
        "echo  The extension now contains a .git folder for future updates.",
        "echo  Start Revit to use the new version.",
        "echo.",
        "goto :done",
        "",
        ":fail",
        "echo.",
        "echo  Force update FAILED. See the error above.",
        "echo.",
        "",
        ":done",
        "pause",
        "(goto) 2>nul & del /f /q \"%~f0\"",
    ]

    try:
        with open(bat_path, "w") as fh:
            fh.write("\r\n".join(lines) + "\r\n")
        return bat_path
    except Exception:
        return None


def _launch_bat_in_console(bat_path):
    """Spawn the bat file in a new visible console window, detached from Revit.
    Returns True if the process launched successfully."""
    try:
        os.startfile(bat_path)
        return True
    except Exception:
        pass
    try:
        subprocess.Popen(
            ["cmd", "/c", bat_path],
            creationflags=_CREATE_NEW_CONSOLE | _CREATE_NEW_PROCESS_GROUP,
        )
        return True
    except Exception:
        return False


def _launch_manual_deferred_update(repo_info, repo_root):
    target_branch = DEFAULT_UPDATE_BRANCH
    if repo_info is not None:
        current_branch = str(getattr(repo_info, "branch", "") or "").strip()
        if current_branch:
            target_branch = current_branch

    if repo_info is None:
        _prepare_full_zip_update(repo_root, target_branch)
        return

    bat_path = _write_deferred_update_bat(repo_root, target_branch)
    if not bat_path:
        _alert(
            "Could not create the external updater batch file.\n\n"
            "Please close Revit completely, then run Update WWPTools again.",
            TITLE,
        )
        return

    launched = _launch_bat_in_console(bat_path)
    if launched:
        _alert(
            "The external WWPTools updater was created and launched.\n\n"
            "Close all Revit windows, then press any key in the console.\n"
            "If Revit is still running, it will ask again.\n\n"
            "Script location:\n"
            "{}".format(bat_path),
            TITLE,
        )
    else:
        _alert(
            "The external WWPTools updater was created, but Windows did not launch it automatically.\n\n"
            "Close Revit, then double-click this script:\n"
            "{}".format(bat_path),
            TITLE,
        )
        try:
            subprocess.Popen(
                ["explorer", "/select,", bat_path],
                shell=False,
                creationflags=_DETACHED_PROCESS | _CREATE_NEW_PROCESS_GROUP,
            )
        except Exception:
            pass


def _launch_force_git_update():
    pending_dir = _force_pending_dir()
    prepared_clone = _force_temp_clone_path()
    ready_file = os.path.normpath(os.path.join(pending_dir, "ForceClone.ready"))
    fail_file = os.path.normpath(os.path.join(pending_dir, "ForceClone.failed.txt"))
    status_file = os.path.normpath(os.path.join(pending_dir, "ForceClone.status.txt"))

    _delete_file_if_exists(ready_file)
    _delete_file_if_exists(fail_file)
    _write_text_file(status_file, "Starting Force Updater...")

    bat_path = _write_force_git_update_bat(prepared_clone, ready_file, fail_file, status_file)
    if not bat_path:
        _alert(
            "Could not create the Force Updater batch file.",
            TITLE,
        )
        return

    launched = _launch_bat_in_console(bat_path)
    if not launched:
        _alert(
            "Force Updater was created, but Windows did not launch it automatically.\n\n"
            "Double-click this script to watch the preparation and update process:\n"
            "{}".format(bat_path),
            TITLE,
        )
        try:
            subprocess.Popen(
                ["explorer", "/select,", bat_path],
                shell=False,
                creationflags=_DETACHED_PROCESS | _CREATE_NEW_PROCESS_GROUP,
            )
        except Exception:
            pass

    try:
        _prepare_force_git_clone(prepared_clone, ready_file, fail_file, status_file)
    except Exception as clone_err:
        _alert(
            "Could not prepare a fresh git clone for Force Updater.\n\n"
            "{}\n\n"
            "Check the internet connection, then run Force Updater again.".format(clone_err),
            TITLE,
        )
        return

    if launched:
        _alert(
            "Force Updater finished preparing the fresh clone.\n\n"
            "The console window will now ask users to close all Revit windows,\n"
            "then press any key.\n"
            "If Revit is still running, it will ask again.\n\n"
            "After Revit closes, it will delete and recreate:\n"
            "{}\n\n"
            "The replacement clone is already prepared here:\n"
            "{}".format(
                _force_extension_path(),
                prepared_clone,
            ),
            TITLE,
        )


# ---------------------------------------------------------------------------
# Main update flow
# ---------------------------------------------------------------------------


def _check_for_updates():
    """Primary update path: check GitHub releases and show the LDM-style
    TaskDialog with Install / Remind later / Skip options."""
    import WWP_update_service as update_svc

    try:
        release = update_svc.get_latest_release()
    except Exception as e:
        update_svc.show_check_failed(str(e))
        return

    installed = update_svc.get_installed_version()
    if not update_svc.is_newer(release.version, installed):
        update_svc.show_up_to_date()
        return

    update_svc.show_update_prompt(release, offer_skip=False)


def main():
    repo_root = _extension_root()
    if FORCE_GENERATE_UPDATER or MANUAL_GENERATE_UPDATER:
        import WWP_update_service as update_svc
        message = update_svc.code_folder_message(repo_root)
        if message:
            _alert(message)
            return
    repo_info = _discover_repo(repo_root)
    if FORCE_GENERATE_UPDATER:
        _launch_force_git_update()
        return
    if MANUAL_GENERATE_UPDATER:
        _launch_manual_deferred_update(repo_info, repo_root)
        return
    _check_for_updates()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        try:
            import WWP_uiUtils as ui
            ui.uiUtils_show_error(TITLE, traceback.format_exc())
        except Exception:
            _alert(traceback.format_exc(), TITLE)
