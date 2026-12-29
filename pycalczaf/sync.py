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
import subprocess
import re
import datetime
import io
import tempfile

# Third party modules.
import requests

# Local modules.

# Globals and constants variables.
logger = logging.getLogger(__name__)

VERSION_FILENAME = 'VERSION.TXT'

SOURCE_DIRNAME = 'calczaf_source'

DOWNLOAD_TIMEOUT_S = 60


def parse_version(fp):
    changes = {}
    tags = {}

    change_pattern = re.compile(r'^\d{1,2}/\d{1,2}/\d{1,2}' + '\t')
    tag_pattern = re.compile(r'v. \d+')

    lines = []
    for line in fp:
        line = line.strip()
        if not line:
            continue

        dt = None
        if change_pattern.match(line):
            lines = []
            dt, line = line.split('\t', 1)
            try:
                dt = datetime.datetime.strptime(dt, '%m/%d/%y')
            except ValueError:
                continue
            changes[dt] = lines
            lines.append(line)
        elif tag_pattern.match(line):
            if dt is not None:
                tag_value = line[2:].split('\t', 1)[0].strip()
                if tag_value.endswith('.'):
                    tag_value = tag_value[:-1]
                tags[dt] = tag_value
        else:
            lines.append(line)

    return changes, tags


def pull(work_dir, repos_url):
    logger.info('Running git pull/clone...')
    if '.git' in os.listdir(work_dir):
        args = ['git', 'pull']
    else:
        args = ['git', 'clone', repos_url, work_dir]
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


def commit(work_dir: str, message: str, tag: str | None, do_commit: bool = True, push: bool = True) -> None:
    """
    Commit the changes of the CalcZAF source folder, then tag and push them.

    :param work_dir: Root of the git repository.
    :param message: Commit message.
    :param tag: Name of the tag to create, None for no tag.
    :param do_commit: False to only log the git commands.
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
    if tag is not None and do_commit:
        logger.info('Running git tag...')
        args = ['git', 'tag', tag]
        subprocess.check_call(args, cwd=work_dir)
        logger.info('Running git tag... DONE')
        has_tag = True

    logger.info('Running git push...')
    args = ['git', 'push', '--all']
    if not push:
        args.append('--dry-run')
        return
    subprocess.check_call(args, cwd=work_dir)

    if has_tag:
        args = ['git', 'push', '--tags']
        if not push:
            args.append('--dry-run')
            return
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
    new_tags = dict((dt, val) for dt, val in new_tags.items() if dt not in old_tags)

    new_tag = new_tags[max(new_tags)] if new_tags else None
    logger.info('Comparing versions... DONE')

    for new_change in new_changes:
        logger.debug(new_change)

    for new_tag in new_tags:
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


def setup(work_dir):
    user_work_dir = True
    if not work_dir:
        work_dir = tempfile.mkdtemp()
        user_work_dir = False
        logger.info('Created work directory: %s', work_dir)

    if not os.path.exists(work_dir):
        os.makedirs(work_dir)
        logger.info('Created work directory: %s', work_dir)

    return work_dir, user_work_dir


def teardown(work_dir, user_work_dir, zip_filepath, user_zip):
    if not user_work_dir:
        shutil.rmtree(work_dir)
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
                        help='Do not commit change')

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
