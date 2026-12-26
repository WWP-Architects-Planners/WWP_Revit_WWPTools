import os
import runpy
import sys

from pyrevit import forms, script
from pyrevit.coreutils import git as pygit
from System.Windows import Visibility


script_dir = os.path.dirname(__file__)
lib_path = os.path.abspath(os.path.join(script_dir, "..", "..", "..", "lib"))
if lib_path not in sys.path:
    sys.path.insert(0, lib_path)

from WWP_versioning import get_installed_version
import WWP_telemetry
import WWP_uiUtils as ui


WEBSITE_URL = "https://wwparchitects.com"
GUIDEBOOK_URL = "https://wwparchitects.gitbook.io/wwparchitects/software/wwptools"
GITHUB_URL = "https://github.com/WWP-Architects-Planners/WWP_Revit_WWPTools"
RELEASE_URL = "https://github.com/WWP-Architects-Planners/WWP_Revit_WWPTools/releases/latest"


def _extension_root():
    return os.path.normpath(os.path.join(script_dir, "..", "..", ".."))


def _discover_repo():
    try:
        repo_path = pygit.libgit.Repository.Discover(_extension_root())
    except Exception:
        return None
    if not repo_path:
        return None
    try:
        return pygit.get_repo(repo_path)
    except Exception:
        return None


class AboutWindow(forms.WPFWindow):
    def __init__(self, xaml_file):
        ui.uiUtils_ensure_theme()
        forms.WPFWindow.__init__(self, xaml_file)
        ui.uiUtils_apply_window_theme(self)

        version = get_installed_version("dev")
        self.logo_path = os.path.normpath(os.path.join(_extension_root(), "lib", "WWPtools-logo.png"))
        self.Title = "About WWPTools v{}".format(version)
        self.TitleText.Text = "WWPTools"
        self.SubtitleText.Text = "WW+P Revit productivity tools and automation workflows."
        self.VersionText.Text = "Version v{}".format(version)
        self.BodyText.Text = (
            "Use this panel to quickly open WWP resources, release notes, and the GitHub repository."
        )
        self.FooterText.Text = "Click anywhere outside the content panel or press any key to close."

        ui.uiUtils_load_logo(self.LogoImage, self.logo_path)

        repo_info = _discover_repo()
        if repo_info:
            self.BranchBadge.Visibility = Visibility.Visible
            self.CommitBadge.Visibility = Visibility.Visible
            self.BranchText.Text = "Branch {}".format(repo_info.branch)
            self.CommitText.Text = "Commit {}".format(repo_info.last_commit_hash[:7])

        self.WebsiteButton.Click += self._open_website
        self.GuidebookButton.Click += self._open_guidebook
        self.GithubButton.Click += self._open_github
        self.ReleaseButton.Click += self._open_release

        # The updater shows its own messages, so it starts after this window has closed.
        self.updater_options = None
        self.UpdateButton.Click += lambda sender, args: self._close_and_update({})
        self.UpdaterButton.Click += lambda sender, args: self._close_and_update({"MANUAL_GENERATE_UPDATER": True})
        self.RepairButton.Click += self._reinstall

        self.TelemetryCheckBox.IsChecked = WWP_telemetry.is_telemetry_enabled()

    def _close_and_update(self, options):
        self.updater_options = options
        self.Close()

    def _reinstall(self, sender, args):
        if ui.uiUtils_confirm("Replace WWPTools with a fresh copy?", title="Reinstall WWPTools"):
            self._close_and_update({"FORCE_GENERATE_UPDATER": True})

    def _open_website(self, sender, args):
        script.open_url(WEBSITE_URL)

    def _open_guidebook(self, sender, args):
        script.open_url(GUIDEBOOK_URL)

    def _open_github(self, sender, args):
        script.open_url(GITHUB_URL)

    def _open_release(self, sender, args):
        script.open_url(RELEASE_URL)

    def on_telemetry_changed(self, sender, args):
        WWP_telemetry.set_telemetry_enabled(self.TelemetryCheckBox.IsChecked == True)

    def handleclick(self, sender, args):
        self.Close()


about = AboutWindow("AboutWindow.xaml")
about.show_dialog()
if about.updater_options is not None:
    runpy.run_path(os.path.join(lib_path, "WWP_updater.py"), init_globals=about.updater_options, run_name="__main__")
