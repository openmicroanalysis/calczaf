"""
Script to synchronize CalcZAF source code from Probe Software with GitHub using
Travis CI.
Steps:

  * Pull repository from GitHub
  * Download ZIP containing CalcZAF source code from Probe Software website
  * Parse version text file and compare for new changes
  * Extract files from ZIP in the folder calczaf_source
  * Add modified files, commit and push to GitHub
"""

# Standard library modules.
import logging
import os
import zipfile
import argparse
import shutil
import stat
import subprocess
import re
import datetime
import io
import tempfile
from collections.abc import Callable, Iterable

# Third party modules.
import requests

# Local modules.

# Globals and constants variables.
logger = logging.getLogger(__name__)

VERSION_FILENAME = 'VERSION.TXT'

SOURCE_DIRNAME = 'calczaf_source'

DOWNLOAD_TIMEOUT_S = 60

CHANGE_PATTERN = re.compile(r'(?P<date>\d{1,2}/\d{1,2}/(?:\d{4}|\d{1,2}))(?:\s*\t\s*(?P<note>.*))?$')

# The tab or the end of the line excludes notes such as "v. 2.46 of the OMNI driver."
TAG_PATTERN = re.compile(r'v\.\s*(?P<version>\d+(?:\.\d+)+)\.?(?:\s*\t\s*(?P<note>.*))?$')


def parse_version(fp: Iterable[str]) -> tuple[dict[datetime.datetime, list[str]], dict[datetime.datetime, str]]:
    """
    Parse the change notes of the CalcZAF version file.

    An entry starts with a date (month/day/year) and a tab, followed by the first
    line of the note. The next lines continue the note, until the next date. A line
    such as `v. 14.4.6` gives the version of the entry above it, and can be followed
    by a tab and more text of the note::

        12/17/26<tab>Modify Import Positions to message user in status
        v. 14.4.6<tab>control when loading Increment dialog.
        <tab><tab>Update reference manual.

    Blank lines, and the spaces around each line, are ignored. The text before the
    first date is ignored. An entry with an impossible date is skipped. If a date is
    repeated, its notes are joined and the first version, the newest, is kept.

    :param fp: Lines of the version file, for example an opened text file.
    :return: Lines of the change notes by date, and version by date.
    """
    changes = {}
    tags = {}

    dt = None
    for line in fp:
        line = line.strip()
        if not line:
            continue

        if match := CHANGE_PATTERN.match(line):
            dt = parse_date(match['date'])
            if dt is not None:
                changes.setdefault(dt, [])
            line = match['note']
        elif match := TAG_PATTERN.match(line):
            if dt is not None:
                tags.setdefault(dt, match['version'])
            line = match['note']

        if dt is not None and line:
            changes[dt].append(line)

    return changes, tags


def parse_date(text: str) -> datetime.datetime | None:
    """
    Parse a date of the CalcZAF version file.

    :param text: Date as month/day/year, with a two-digit or four-digit year.
    :return: The date, or None if it does not exist.
    """
    year_format = '%Y' if len(text.rsplit('/', 1)[1]) == 4 else '%y'
    try:
        return datetime.datetime.strptime(text, '%m/%d/' + year_format)
    except ValueError:
        return None


def pull(work_dir: str, repos_url: str) -> None:
    """
    Update the repository in the working directory, or clone it if there is none.

    An existing repository is updated from its own remote: `repos_url` is only used
    to clone. The working directory must exist, and be empty for a clone.

    :param work_dir: Root of the git repository.
    :param repos_url: Url of the repository to clone.
    :return: None
    :raises subprocess.CalledProcessError: If git fails, for example if local changes
        would be overwritten or if the directory to clone into is not empty.
    """
    logger.info('Running git pull/clone...')
    if '.git' in os.listdir(work_dir):
        args = ['git', 'pull']
    else:
        # git runs in work_dir, so a relative work_dir here would be applied twice.
        args = ['git', 'clone', repos_url, '.']
    subprocess.check_call(args, cwd=work_dir)
    logger.info('Running git pull/clone... DONE')


def has_changes(work_dir: str) -> bool:
    """
    Check if the CalcZAF source folder has uncommitted changes.

    :param work_dir: Root of the git repository.
    :return: True if a file was added, modified or removed in the source folder.
    """
    logger.info('Running git status...')
    args = ['git', 'status', '--porcelain', '--', SOURCE_DIRNAME]
    output = subprocess.check_output(args, cwd=work_dir, universal_newlines=True)
    logger.info('Running git status... DONE')
    return bool(output)


def tag_exists(work_dir: str, tag: str) -> bool:
    """
    Check if a tag exists in the local repository.

    :param work_dir: Root of the git repository.
    :param tag: Name of the tag.
    :return: True if the tag exists.
    """
    args = ['git', 'tag', '--list', tag]
    return bool(subprocess.check_output(args, cwd=work_dir, universal_newlines=True))


def commit(work_dir: str, message: str, tag: str | None, do_commit: bool = True, push: bool = True) -> None:
    """
    Commit the changes of the CalcZAF source folder, then tag and push them.

    :param work_dir: Root of the git repository.
    :param message: Commit message.
    :param tag: Name of the tag to create, None for no tag.
    :param do_commit: False to only log the git commands, without commit, tag or push.
    :param push: False to skip the push.
    :return: None
    """
    logger.info('Running git add...')
    args = ['git', 'add', '--', SOURCE_DIRNAME]
    if not do_commit:
        args.insert(2, '--dry-run')
    logger.debug(args)
    if do_commit:
        subprocess.check_call(args, cwd=work_dir)
    logger.info('Running git add... DONE')

    # git status also lists files that differ only by their line endings (autocrlf).
    # Once added, they are identical to the last commit and git commit would fail.
    args = ['git', 'diff', '--cached', '--quiet', '--', SOURCE_DIRNAME]
    if do_commit and subprocess.call(args, cwd=work_dir) == 0:
        logger.info('Nothing to commit')
        return

    logger.info('Running git commit...')
    # The path keeps project files that are already staged out of the commit.
    args = ['git', 'commit', '-m', message, '--', SOURCE_DIRNAME]
    if not do_commit:
        args.insert(2, '--dry-run')
    logger.debug(args)
    if do_commit:
        subprocess.check_call(args, cwd=work_dir)
    logger.info('Running git commit... DONE')

    has_tag = False
    if tag is not None and do_commit and tag_exists(work_dir, tag):
        logger.warning('Tag %s already exists. Skipped', tag)
    elif tag is not None and do_commit:
        logger.info('Running git tag...')
        args = ['git', 'tag', tag]
        subprocess.check_call(args, cwd=work_dir)
        logger.info('Running git tag... DONE')
        has_tag = True

    # Without a new commit, a push would only send unrelated local commits.
    if not push or not do_commit:
        logger.info('Push skipped')
        return

    logger.info('Running git push...')
    args = ['git', 'push', '--all']
    subprocess.check_call(args, cwd=work_dir)

    if has_tag:
        args = ['git', 'push', '--tags']
        subprocess.check_call(args, cwd=work_dir)

    logger.info('Running git push... DONE')


def compare(filepath: str, work_dir: str) -> tuple[dict[datetime.datetime, list[str]], str | None]:
    """
    Find the entries of the zip version file missing from the repository version file.

    :param filepath: Path of the CalcZAF source zip file.
    :param work_dir: Root of the git repository.
    :return: New change notes by date, and the new tag or None.
    """
    logger.info('Reading current version...')
    work_filepath = os.path.join(work_dir, SOURCE_DIRNAME, VERSION_FILENAME.lower())
    with open(work_filepath, 'r', errors='ignore') as fp:
        old_changes, old_tags = parse_version(fp)

    logger.info('Reading current version... DONE')

    logger.info('Reading zip version...')
    with zipfile.ZipFile(filepath, 'r') as z:
        with io.TextIOWrapper(z.open(VERSION_FILENAME), errors='ignore') as fp:
            new_changes, new_tags = parse_version(fp)
    logger.info('Reading zip version... DONE')

    logger.info('Comparing versions...')

    new_changes = dict((dt, val) for dt, val in new_changes.items() if dt not in old_changes)
    # Compare the versions, not their dates: the author sometimes changes a date, and
    # the tag of a known version already exists.
    known_versions = set(old_tags.values())
    new_tags = dict((dt, val) for dt, val in new_tags.items() if val not in known_versions)

    new_tag = new_tags[max(new_tags)] if new_tags else None
    logger.info('Comparing versions... DONE')

    for new_change in new_changes:
        logger.debug(new_change)

    logger.debug(new_tags)

    return new_changes, new_tag


def compare_remove_files(filepath: str, work_dir: str, no_commit: bool) -> None:
    """
    Remove from the source folder, and commit, the files that are not in the zip file.

    :param filepath: Path of the CalcZAF source zip file.
    :param work_dir: Root of the git repository.
    :param no_commit: True to only simulate the removal.
    :return: None
    """
    logger.info('Comparing files %s...', filepath)

    source_dir = os.path.join(work_dir, SOURCE_DIRNAME)

    zipfile_list = set()
    with zipfile.ZipFile(filepath, 'r') as z:
        for info in z.infolist():
            # Always use lower case
            filename = info.filename.lower()
            zipfile_list.add(filename)
            # Create directory if needed
            dirname = os.path.join(source_dir, os.path.dirname(filename))
            os.makedirs(dirname, exist_ok=True)

    removed_files = set(os.listdir(source_dir)) - zipfile_list

    logger.info('Comparing files %s... DONE', filepath)

    if len(removed_files) > 0:
        for removed_file in removed_files:
            logger.info('Running git rm %s ...', removed_file)
            args = ['git', 'rm', removed_file]
            if no_commit:
                args.append('--dry-run')
            try:
                subprocess.check_call(args, cwd=source_dir)
            except subprocess.CalledProcessError as message:
                logging.warning(message)
            logger.info('Running git rm %s... DONE', removed_file)

        if not no_commit:
            message = "Remove files not in the CalcZAF source zip file."
            logger.info('Running git commit...')
            # The path keeps project files that are already staged out of the commit.
            args = ['git', 'commit', '-m', message, '--', SOURCE_DIRNAME]
            try:
                subprocess.check_call(args, cwd=work_dir)
            except subprocess.CalledProcessError as message:
                logging.warning(message)
            logger.info('Running git commit... DONE')


def extract(filepath: str, work_dir: str) -> None:
    """
    Extract the zip file in the source folder, with lower case filenames.

    :param filepath: Path of the CalcZAF source zip file.
    :param work_dir: Root of the git repository.
    :return: None
    """
    logger.info('Extracting %s...', filepath)

    source_dir = os.path.join(work_dir, SOURCE_DIRNAME)

    with zipfile.ZipFile(filepath, 'r') as z:
        for info in z.infolist():
            # Always use lower case
            filename = info.filename.lower()

            # Create directory if needed
            dirname = os.path.join(source_dir, os.path.dirname(filename))
            os.makedirs(dirname, exist_ok=True)

            # Write filename
            destination_path = os.path.join(source_dir, filename)
            with z.open(info, 'r') as fi, open(destination_path, 'wb') as fo:
                fo.write(fi.read())

    logger.info('Extracting %s... DONE', filepath)


def create_commit_message(changes: dict[datetime.datetime, list[str]]) -> str:
    """
    Create the message of the synchronization commit.

    The first line gives the current date and time. The notes follow, from the oldest
    to the newest date, or a line explaining that there are none.

    :param changes: New change notes by date, empty if only files changed.
    :return: Commit message.
    """
    logger.info('Create commit message...')

    message = []
    message += ['Auto-sync on %s' % datetime.datetime.now().strftime('%Y/%m/%d %H:%M:%S'), '']

    for dt in sorted(changes):
        message.append(dt.strftime('%Y/%m/%d'))
        for line in changes[dt]:
            message.append(' ' * 4 + line)

    if not changes:
        message.append('Files changed without a new %s entry' % VERSION_FILENAME)

    logger.info('Create commit message... DONE')

    return '\n'.join(message)


def get_zip_file(url: str) -> tuple[str, bool]:
    """
    Get the CalcZAF source zip file, downloaded only once in a temporary file.

    :param url: Url of the zip file, or path of a local zip file.
    :return: Path of the zip file, and True if it is a local file of the user.
    :raises ValueError: If the downloaded content is not a zip file.
    """
    if os.path.isfile(url):
        return url, True

    logger.info('Downloading %s...', url)
    response = requests.get(url, timeout=DOWNLOAD_TIMEOUT_S)
    response.raise_for_status()

    # The website sometimes answers with a small web page and a success status.
    if not zipfile.is_zipfile(io.BytesIO(response.content)):
        raise ValueError('The content of %s is not a valid ZIP file: %d bytes, type %s, starting with %r' % (
            url, len(response.content), response.headers.get('Content-Type'), response.content[:200]))

    with tempfile.NamedTemporaryFile(suffix='.zip', delete=False) as file:
        file.write(response.content)
    logger.info('Downloading %s... DONE', url)

    return file.name, False


def setup(work_dir: str | None) -> tuple[str, bool]:
    """
    Prepare the working directory.

    :param work_dir: Working directory, created if it does not exist. If None or
        empty, a new temporary directory is created.
    :return: Path of the working directory, and True if it was chosen by the user,
        False if it is a temporary directory to remove at the end.
    """
    user_work_dir = True
    if not work_dir:
        work_dir = tempfile.mkdtemp()
        user_work_dir = False
        logger.info('Created work directory: %s', work_dir)

    if not os.path.exists(work_dir):
        os.makedirs(work_dir)
        logger.info('Created work directory: %s', work_dir)

    return work_dir, user_work_dir


def remove_read_only(function: Callable[[str], object], path: str, error: Exception) -> None:
    """
    Make a file writable and retry its removal, as error handler of `shutil.rmtree`.

    Git object files are read-only, which prevents their removal on Windows.

    :param function: Function that failed to remove the file.
    :param path: Path of the file.
    :param error: Error raised by the function.
    :return: None
    :raises Exception: The original error if it is not about permissions, or the
        error of the second try.
    """
    if not isinstance(error, PermissionError):
        raise error
    os.chmod(path, stat.S_IWRITE)
    function(path)


def teardown(work_dir: str, user_work_dir: bool, zip_filepath: str, user_zip: bool) -> None:
    """
    Remove the temporary directory and zip file, but never those of the user.

    :param work_dir: Working directory returned by `setup`.
    :param user_work_dir: True to keep the working directory.
    :param zip_filepath: Path of the zip file returned by `get_zip_file`.
    :param user_zip: True to keep the zip file.
    :return: None
    """
    if not user_work_dir:
        shutil.rmtree(work_dir, onexc=remove_read_only)
        logger.info('Removed work directory: %s', work_dir)
    if not user_zip:
        os.remove(zip_filepath)


def main() -> None:
    """
    Run the synchronization from the command line arguments.

    :return: None
    """
    description = 'Sync CalcZAF from Probe Software to openMicroanalysis GitHub'
    parser = argparse.ArgumentParser(description=description)

    parser.add_argument('-v', '--verbose', action='store_true', default=False,
                        help='Verbose mode')
    # noinspection SpellCheckingInspection
    parser.add_argument('-w', '--workdir', help='Working directory')
    parser.add_argument('-u', '--url',
                        default='https://probesoftware.com/download/CALCZAF_SOURCE-E2.ZIP',
                        help='Url or local path of the CalcZAF source zip file')
    parser.add_argument('--reposurl', default='git@github.com:openmicroanalysis/calczaf.git')
    parser.add_argument('--no-pull', action='store_true', default=False,
                        help='Do not pull in working directory')
    parser.add_argument('--no-push', action='store_true', default=False,
                        help='Do not push after commit')
    parser.add_argument('--no-commit', action='store_true', default=False,
                        help='Do not commit change, nor push')

    args = parser.parse_args()

    level = logging.DEBUG if args.verbose else logging.INFO
    logger.addHandler(logging.StreamHandler())
    logger.setLevel(level)

    no_pull = args.no_pull
    if no_pull:
        logger.info('Pull disabled')
    no_commit = args.no_commit
    if no_commit:
        logger.info('Commit disabled')
    no_push = args.no_push
    if no_push:
        logger.info('Push disabled')

    work_dir = args.workdir
    work_dir, user_work_dir = setup(work_dir)

    # Pull repository
    repos_url = args.reposurl
    if not no_pull:
        pull(work_dir, repos_url)

    # Download zip
    zip_filepath, user_zip = get_zip_file(args.url)

    # Compare versions
    version_changes, tag = compare(zip_filepath, work_dir)
    logger.info('%i new changes found in VERSION.TXT', len(version_changes))

    # Compare files
    compare_remove_files(zip_filepath, work_dir, no_commit)

    # Extract zip in source folder
    extract(zip_filepath, work_dir)

    # Check after the extraction to detect files changed without a new version entry
    has_repos_changes = has_changes(work_dir)
    if has_repos_changes:
        logger.info('has changes found in repository')

    # Commit changes, if any
    if version_changes or has_repos_changes:
        message = create_commit_message(version_changes)
        logger.info('Message: %s', message)

        logger.info('Commit change.')
        commit(work_dir, message, tag, do_commit=not no_commit, push=not no_push)

    # Clean up
    teardown(work_dir, user_work_dir, zip_filepath, user_zip)


if __name__ == '__main__':
    main()
