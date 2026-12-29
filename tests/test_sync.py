"""Tests for the CalcZAF synchronization script `.github/sync.py`."""

# Standard library modules.
import importlib.util
import subprocess
import sys
import zipfile
from pathlib import Path
from types import ModuleType

# Third party modules.
import pytest

# Globals and constants variables.
SYNC_PATH = Path(__file__).parents[1] / ".github" / "sync.py"

ZIP_FILENAME = "CALCZAF_SOURCE-E2.ZIP"

OLD_VERSION = "01/02/26\tOld change\n"

NEW_VERSION = "01/03/26\tNew change\n" + OLD_VERSION

NO_NOTES_LINE = "Files changed without a new VERSION.TXT entry"


def load_sync() -> ModuleType:
    """Load the script by path, because `.github` is not an importable package.

    :return: The loaded `sync` module.
    """
    spec = importlib.util.spec_from_file_location("sync", SYNC_PATH)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def git(repo: Path, *args: str) -> str:
    """Run a git command.

    :param repo: Repository in which to run the command.
    :param args: Arguments given to git.
    :return: Standard output of the command.
    """
    return subprocess.check_output(["git", *args], cwd=repo, text=True)


def changed_files(repo: Path, revisions: str) -> set[str]:
    """List the files changed in a range of commits.

    :param repo: Repository to inspect.
    :param revisions: Range of commits.
    :return: Paths relative to the repository root.
    """
    return set(git(repo, "diff", "--name-only", revisions).splitlines())


@pytest.fixture
def repo(tmp_path: Path) -> Path:
    """Create a repository with project files and a synchronized source folder.

    :param tmp_path: Temporary folder provided by pytest.
    :return: Path of the repository.
    """
    path = tmp_path / "repo"
    # LF everywhere: on Windows the default would differ from the ZIP content.
    source = path / "calczaf_source"
    source.mkdir(parents=True)
    (path / "readme.md").write_text("readme\n")
    (path / "pyproject.toml").write_text("[project]\n")
    (source / "version.txt").write_text(OLD_VERSION, newline="\n")
    (source / "absorb.bas").write_text("old\n", newline="\n")
    (source / "obsolete.bas").write_text("obsolete\n", newline="\n")

    git(path, "init", "-q")
    git(path, "config", "user.name", "test")
    git(path, "config", "user.email", "test@example.com")
    git(path, "config", "core.autocrlf", "false")
    git(path, "config", "commit.gpgsign", "false")
    git(path, "add", ".")
    git(path, "commit", "-q", "-m", "Initial")
    git(path, "tag", "start")
    return path


@pytest.fixture
def run_sync(repo: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    """Provide a function running the whole script offline on a fake ZIP.

    :param repo: Repository to synchronize.
    :param tmp_path: Temporary folder provided by pytest.
    :param monkeypatch: Pytest helper to change the arguments and the folder.
    :return: Function taking the ZIP content and optional extra arguments.
    """
    download_dir = tmp_path / "download"
    download_dir.mkdir()
    # The script uses the ZIP found in the current folder instead of downloading.
    monkeypatch.chdir(download_dir)
    zip_path = download_dir / ZIP_FILENAME

    def run(files: dict[str, str], *extra_args: str) -> None:
        with zipfile.ZipFile(zip_path, "w") as z:
            for name, content in files.items():
                z.writestr(name, content)
        monkeypatch.setattr(sys, "argv", [
            "sync.py", "--no-pull", "--no-push", "--workdir", str(repo),
            "--url", str(zip_path), *extra_args])
        load_sync().main()

    return run


def zip_files(**changes: str) -> dict[str, str]:
    """Build a ZIP content identical to the repository, except for changes.

    :param changes: New content by file stem: `version`, `absorb` or `obsolete`.
    :return: File contents by upper case filename.
    """
    contents = {"version": OLD_VERSION, "absorb": "old\n", "obsolete": "obsolete\n"} | changes
    return {"VERSION.TXT": contents["version"], "ABSORB.BAS": contents["absorb"],
            "Obsolete.bas": contents["obsolete"]}


def test_extract_lowercase_in_source_folder_only(repo: Path, run_sync) -> None:
    run_sync(zip_files(version=NEW_VERSION) | {"NewFile.BAS": "new\n"})

    assert (repo / "calczaf_source" / "newfile.bas").read_text() == "new\n"
    names = {path.name for path in (repo / "calczaf_source").iterdir()}
    assert names == {"version.txt", "absorb.bas", "obsolete.bas", "newfile.bas"}
    root_names = {path.name for path in repo.iterdir()}
    assert root_names == {".git", "readme.md", "pyproject.toml", "calczaf_source"}


def test_remove_only_files_of_source_folder(repo: Path, run_sync) -> None:
    files = zip_files(version=NEW_VERSION)
    del files["Obsolete.bas"]

    run_sync(files)

    assert not (repo / "calczaf_source" / "obsolete.bas").exists()
    assert (repo / "readme.md").read_text() == "readme\n"
    assert (repo / "pyproject.toml").read_text() == "[project]\n"
    assert changed_files(repo, "start..HEAD") == {
        "calczaf_source/obsolete.bas", "calczaf_source/version.txt"}


def test_version_read_from_source_folder(repo: Path, run_sync) -> None:
    # A misleading file at the root must not hide the new version.
    (repo / "version.txt").write_text(NEW_VERSION)

    run_sync(zip_files(version=NEW_VERSION))

    message = git(repo, "log", "-1", "--format=%B")
    assert "New change" in message
    assert "Old change" not in message
    assert NO_NOTES_LINE not in message


@pytest.mark.parametrize("staged", [False, True])
def test_commit_excludes_other_modified_files(repo: Path, run_sync, staged: bool) -> None:
    (repo / "readme.md").write_text("work in progress\n")
    if staged:
        git(repo, "add", "readme.md")
    files = zip_files(version=NEW_VERSION, absorb="new\n")
    del files["Obsolete.bas"]

    run_sync(files)

    assert changed_files(repo, "start..HEAD") == {
        "calczaf_source/version.txt", "calczaf_source/absorb.bas", "calczaf_source/obsolete.bas"}
    assert git(repo, "status", "--porcelain").split() == ["M", "readme.md"]


def test_commit_files_changed_without_version_notes(repo: Path, run_sync) -> None:
    run_sync(zip_files(absorb="new\n"))

    assert changed_files(repo, "start..HEAD") == {"calczaf_source/absorb.bas"}
    message = git(repo, "log", "-1", "--format=%B")
    assert message.startswith("Auto-sync on ")
    assert NO_NOTES_LINE in message


def test_no_commit_when_nothing_changed(repo: Path, run_sync) -> None:
    # A modified project file alone must not trigger a synchronization commit.
    (repo / "readme.md").write_text("work in progress\n")

    run_sync(zip_files())

    assert git(repo, "rev-list", "--count", "start..HEAD").strip() == "0"


def test_no_commit_when_only_line_endings_differ(repo: Path, run_sync) -> None:
    # With autocrlf, git status lists these files although there is nothing to commit.
    git(repo, "config", "core.autocrlf", "true")
    for path in (repo / "calczaf_source").iterdir():
        path.unlink()
    git(repo, "checkout", "--", "calczaf_source")
    assert b"\r\n" in (repo / "calczaf_source" / "absorb.bas").read_bytes()

    run_sync(zip_files())

    assert git(repo, "rev-list", "--count", "start..HEAD").strip() == "0"


def test_no_commit_option(repo: Path, run_sync) -> None:
    files = zip_files(version=NEW_VERSION, absorb="new\n")
    del files["Obsolete.bas"]

    run_sync(files, "--no-commit")

    assert git(repo, "rev-list", "--count", "start..HEAD").strip() == "0"
    assert (repo / "calczaf_source" / "obsolete.bas").exists()
