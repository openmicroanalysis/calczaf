"""Tests for the CalcZAF synchronization script `pycalczaf/sync.py`."""

# Standard library modules.
import re
import runpy
import subprocess
import sys
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path

# Third party modules.
import pytest

# Project modules.
from pycalczaf import sync

# Globals and constants variables.
ZIP_FILENAME = "CALCZAF_SOURCE-E2.ZIP"

URL = "https://example.com/" + ZIP_FILENAME

OLD_VERSION = "01/02/26\tOld change\n"

NEW_VERSION = "01/03/26\tNew change\n" + OLD_VERSION

NO_NOTES_LINE = "Files changed without a new VERSION.TXT entry"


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
    monkeypatch.chdir(download_dir)
    zip_path = download_dir / ZIP_FILENAME

    def run(files: dict[str, str], *extra_args: str) -> None:
        with zipfile.ZipFile(zip_path, "w") as z:
            for name, content in files.items():
                z.writestr(name, content)
        monkeypatch.setattr(sys, "argv", [
            "sync.py", "--no-pull", "--no-push", "--workdir", str(repo),
            "--url", str(zip_path), *extra_args])
        # main adds a handler at each call, tied to the output captured for one test.
        monkeypatch.setattr(sync.logger, "handlers", [])
        sync.main()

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


class FakeResponse:
    """Minimal replacement of the response of `requests.get`."""

    def __init__(self, content: bytes, content_type: str) -> None:
        """Create a successful response.

        :param content: Body of the response.
        :param content_type: Value of the Content-Type header.
        """
        self.content = content
        self.headers = {"Content-Type": content_type}
        self.status_code = 200
        self.ok = True
        self.url = URL

    def raise_for_status(self) -> None:
        """Do nothing, because the response is successful."""


def serve(monkeypatch: pytest.MonkeyPatch, response: FakeResponse) -> list[str]:
    """Replace the network access by a fixed response.

    :param monkeypatch: Pytest helper to replace the download function.
    :param response: Response of every download.
    :return: List filled with the url of each download.
    """
    urls = []

    def get(url: str, **_kwargs) -> FakeResponse:
        urls.append(url)
        return response

    monkeypatch.setattr("requests.get", get)
    # Without network, whichever function is used to download.
    monkeypatch.setattr("urllib.request.urlopen", lambda *_args, **_kwargs: pytest.fail("Second download"))
    return urls


def test_download_once_and_ignore_leftover_zip(repo: Path, run_sync, tmp_path: Path,
                                               monkeypatch: pytest.MonkeyPatch) -> None:
    served = tmp_path / "served.zip"
    with zipfile.ZipFile(served, "w") as z:
        for name, content in zip_files(version=NEW_VERSION).items():
            z.writestr(name, content)
    urls = serve(monkeypatch, FakeResponse(served.read_bytes(), "application/zip"))

    # run_sync leaves an outdated ZIP in the current folder.
    run_sync(zip_files(absorb="outdated\n"), "--url", URL)

    assert urls == [URL]
    assert changed_files(repo, "start..HEAD") == {"calczaf_source/version.txt"}


def test_download_not_a_zip(repo: Path, run_sync, monkeypatch: pytest.MonkeyPatch) -> None:
    serve(monkeypatch, FakeResponse(b"<html>Please wait</html>", "text/html"))

    with pytest.raises(ValueError, match="not a valid ZIP.*text/html.*Please wait"):
        run_sync(zip_files(version=NEW_VERSION), "--url", URL)

    assert git(repo, "rev-list", "--count", "start..HEAD").strip() == "0"
    assert git(repo, "status", "--porcelain") == ""


def test_tag_new_version(repo: Path, run_sync) -> None:
    (repo / "calczaf_source" / "version.txt").write_text("01/02/26\tOld change\nv. 1.2.2\n", newline="\n")
    git(repo, "commit", "-qam", "Old version")

    run_sync(zip_files(version="01/03/26\tNew change\nv. 1.2.3\n01/02/26\tOld change\nv. 1.2.2\n"))

    assert git(repo, "tag").split() == ["1.2.3", "start"]
    assert git(repo, "rev-parse", "1.2.3") == git(repo, "rev-parse", "HEAD")


def test_tag_only_newest_of_several_versions(repo: Path, run_sync) -> None:
    run_sync(zip_files(version="01/04/26\tB\nv. 1.2.4\n01/03/26\tA\nv. 1.2.3\n" + OLD_VERSION))

    assert git(repo, "tag").split() == ["1.2.4", "start"]


def test_no_tag_when_only_the_date_of_a_version_changed(repo: Path, run_sync) -> None:
    # The tag already exists on GitHub: pushing it again would fail.
    (repo / "calczaf_source" / "version.txt").write_text("01/02/26\tChange\nv. 1.2.3\n", newline="\n")
    git(repo, "commit", "-qam", "Old version")

    run_sync(zip_files(version="01/03/26\tChange\nv. 1.2.3\n"))

    assert git(repo, "tag").split() == ["start"]


def test_existing_tag_is_kept(repo: Path, run_sync) -> None:
    git(repo, "tag", "1.2.3")

    run_sync(zip_files(version="01/03/26\tNew change\nv. 1.2.3\n" + OLD_VERSION))

    assert git(repo, "rev-parse", "1.2.3") == git(repo, "rev-parse", "start")
    assert "New change" in git(repo, "log", "-1", "--format=%B")


def test_pull_clones_in_empty_folder(repo: Path, tmp_path: Path) -> None:
    work_dir = tmp_path / "work"
    work_dir.mkdir()

    sync.pull(str(work_dir), str(repo))

    assert git(work_dir, "rev-parse", "HEAD") == git(repo, "rev-parse", "HEAD")
    assert (work_dir / "calczaf_source" / "absorb.bas").read_text() == "old\n"


def test_pull_clones_in_relative_folder(repo: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    (tmp_path / "work").mkdir()
    monkeypatch.chdir(tmp_path)

    sync.pull("work", str(repo))

    assert (tmp_path / "work" / ".git").is_dir()


def test_pull_updates_existing_repository_from_its_remote(repo: Path, tmp_path: Path) -> None:
    work_dir = tmp_path / "work"
    git(tmp_path, "clone", "-q", str(repo), str(work_dir))
    (repo / "readme.md").write_text("updated\n")
    git(repo, "commit", "-qam", "Update")

    # The url is only used to clone, so an invalid one has no effect here.
    sync.pull(str(work_dir), str(tmp_path / "missing"))

    assert git(work_dir, "rev-parse", "HEAD") == git(repo, "rev-parse", "HEAD")
    assert (work_dir / "readme.md").read_text() == "updated\n"


def test_pull_does_not_overwrite_local_changes(repo: Path, tmp_path: Path) -> None:
    work_dir = tmp_path / "work"
    git(tmp_path, "clone", "-q", str(repo), str(work_dir))
    (repo / "readme.md").write_text("updated\n")
    git(repo, "commit", "-qam", "Update")
    (work_dir / "readme.md").write_text("work in progress\n")

    with pytest.raises(subprocess.CalledProcessError):
        sync.pull(str(work_dir), str(repo))

    assert (work_dir / "readme.md").read_text() == "work in progress\n"


def test_pull_does_not_clone_in_folder_with_files(repo: Path, tmp_path: Path) -> None:
    work_dir = tmp_path / "work"
    work_dir.mkdir()
    (work_dir / "notes.txt").write_text("keep\n")

    with pytest.raises(subprocess.CalledProcessError):
        sync.pull(str(work_dir), str(repo))

    assert [path.name for path in work_dir.iterdir()] == ["notes.txt"]


def test_pull_from_missing_repository(tmp_path: Path) -> None:
    work_dir = tmp_path / "work"
    work_dir.mkdir()

    with pytest.raises(subprocess.CalledProcessError):
        sync.pull(str(work_dir), str(tmp_path / "missing"))


def test_setup_keeps_existing_folder(tmp_path: Path) -> None:
    (tmp_path / "notes.txt").write_text("keep\n")

    assert sync.setup(str(tmp_path)) == (str(tmp_path), True)
    assert (tmp_path / "notes.txt").read_text() == "keep\n"


def test_setup_creates_missing_folders(tmp_path: Path) -> None:
    work_dir = tmp_path / "parent" / "work"

    assert sync.setup(str(work_dir)) == (str(work_dir), True)
    assert work_dir.is_dir()


@pytest.mark.parametrize("work_dir", [None, ""])
def test_setup_creates_temporary_folder(tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
                                        work_dir: str | None) -> None:
    monkeypatch.setattr(tempfile, "tempdir", str(tmp_path))

    path, user_work_dir = sync.setup(work_dir)

    assert not user_work_dir
    assert Path(path).parent == tmp_path
    assert list(Path(path).iterdir()) == []


@pytest.mark.parametrize("user_work_dir", [True, False])
@pytest.mark.parametrize("user_zip", [True, False])
def test_teardown_removes_only_temporary_files(tmp_path: Path, user_work_dir: bool, user_zip: bool) -> None:
    work_dir = tmp_path / "work"
    work_dir.mkdir()
    (work_dir / "file.txt").write_text("text\n")
    zip_path = tmp_path / "source.zip"
    zip_path.write_bytes(b"zip")

    sync.teardown(str(work_dir), user_work_dir, str(zip_path), user_zip)

    assert work_dir.exists() == user_work_dir
    assert zip_path.exists() == user_zip


def test_teardown_removes_temporary_repository(repo: Path, tmp_path: Path) -> None:
    # Git makes its object files read-only, which prevents their removal on Windows.
    zip_path = tmp_path / "source.zip"
    zip_path.write_bytes(b"zip")

    sync.teardown(str(repo), False, str(zip_path), False)

    assert not repo.exists()
    assert not zip_path.exists()


def test_commit_message_sorts_notes_by_date() -> None:
    message = sync.create_commit_message({
        datetime(2026, 12, 25): ["Newest"],
        datetime(2026, 1, 2): ["Oldest", "second line"]})

    title, *body = message.split("\n")
    assert re.fullmatch(r"Auto-sync on \d{4}/\d\d/\d\d \d\d:\d\d:\d\d", title)
    assert body == ["", "2026/01/02", "    Oldest", "    second line", "2026/12/25", "    Newest"]


def test_commit_message_without_notes() -> None:
    assert sync.create_commit_message({}).split("\n")[1:] == ["", NO_NOTES_LINE]


def test_commit_message_with_empty_note() -> None:
    # The official file has a date without any note.
    assert sync.create_commit_message({datetime(2011, 11, 17): []}).split("\n")[1:] == ["", "2011/11/17"]


@pytest.fixture
def remote(repo: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """Create a local bare copy of the repository, to test the push without network.

    :param repo: Repository to copy.
    :param tmp_path: Temporary folder provided by pytest.
    :param monkeypatch: Pytest helper to set the author of the commits in the clones.
    :return: Path of the bare repository.
    """
    for role in ("AUTHOR", "COMMITTER"):
        monkeypatch.setenv(f"GIT_{role}_NAME", "test")
        monkeypatch.setenv(f"GIT_{role}_EMAIL", "test@example.com")
    path = tmp_path / "remote.git"
    git(tmp_path, "clone", "-q", "--bare", str(repo), str(path))
    return path


def run_main(monkeypatch: pytest.MonkeyPatch, zip_path: Path, version: str, *args: str) -> None:
    """Run the script on a ZIP, without the options that disable pull and push.

    :param monkeypatch: Pytest helper to change the arguments.
    :param zip_path: Path of the ZIP to create.
    :param version: Content of the version file in the ZIP.
    :param args: Other arguments of the script.
    """
    with zipfile.ZipFile(zip_path, "w") as z:
        for name, content in zip_files(version=version).items():
            z.writestr(name, content)
    monkeypatch.setattr(sys, "argv", ["sync.py", "--url", str(zip_path), *args])
    monkeypatch.setattr(sync.logger, "handlers", [])
    sync.main()


def test_pull_commit_tag_and_push(remote: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    # Without --workdir, everything is done in a temporary clone.
    temp_dir = tmp_path / "temp"
    temp_dir.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(temp_dir))

    run_main(monkeypatch, tmp_path / "source.zip", "01/03/26\tNew change\nv. 1.2.3\n" + OLD_VERSION,
             "--reposurl", str(remote))

    assert changed_files(remote, "start..HEAD") == {"calczaf_source/version.txt"}
    assert git(remote, "rev-parse", "1.2.3") == git(remote, "rev-parse", "HEAD")
    assert list(temp_dir.iterdir()) == []


def test_push_without_new_version(remote: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    work_dir = tmp_path / "work"
    git(tmp_path, "clone", "-q", str(remote), str(work_dir))

    run_main(monkeypatch, tmp_path / "source.zip", NEW_VERSION, "--workdir", str(work_dir))

    assert changed_files(remote, "start..HEAD") == {"calczaf_source/version.txt"}
    assert git(remote, "tag").split() == ["start"]


def test_no_commit_does_not_push(remote: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    work_dir = tmp_path / "work"
    git(tmp_path, "clone", "-q", str(remote), str(work_dir))
    git(work_dir, "commit", "-q", "--allow-empty", "-m", "Not ready to be pushed")

    run_main(monkeypatch, tmp_path / "source.zip", NEW_VERSION, "--workdir", str(work_dir), "--no-commit")

    assert git(remote, "rev-list", "--count", "start..HEAD").strip() == "0"


def test_untracked_file_in_source_folder_is_not_deleted(repo: Path, run_sync) -> None:
    # git rm refuses to remove this file: the sync must continue and keep it.
    path = repo / "calczaf_source" / "notes.txt"
    path.write_text("keep\n")

    run_sync(zip_files(version=NEW_VERSION))

    assert path.read_text() == "keep\n"
    assert "New change" in git(repo, "log", "-1", "--format=%B")


def test_remove_read_only_reports_other_errors(tmp_path: Path) -> None:
    error = FileNotFoundError("missing")

    with pytest.raises(FileNotFoundError) as info:
        sync.remove_read_only(Path.unlink, str(tmp_path / "missing"), error)

    assert info.value is error


def test_run_as_script(monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]) -> None:
    monkeypatch.setattr(sys, "argv", ["sync.py", "--help"])

    with pytest.raises(SystemExit) as info:
        runpy.run_path(sync.__file__, run_name="__main__")

    assert info.value.code == 0
    assert "--workdir" in capsys.readouterr().out
