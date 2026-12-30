"""Tests for the function `parse_version` of `pycalczaf/sync.py`."""

# Standard library modules.
import io
import re
from datetime import datetime
from pathlib import Path

# Third party modules.
import pytest

# Project modules.
from pycalczaf.sync import parse_version

# Globals and constants variables.
VERSION_PATH = Path(__file__).parents[1] / "calczaf_source" / "version.txt"


def parse_changes(text: str) -> dict[datetime, list[str]]:
    """Parse a text and keep only the change notes.

    :param text: Content of a version file.
    :return: Lines of the change notes by date.
    """
    return parse_version(io.StringIO(text))[0]


@pytest.mark.parametrize("text", ["", "\n  \n\t\n", "Title of the file\n\nUser names\n"])
def test_without_entry(text: str) -> None:
    assert parse_version(io.StringIO(text)) == ({}, {})


def test_several_entries() -> None:
    changes = parse_changes("12/25/26\tFirst\n\n12/17/26\tSecond\n")

    assert changes == {datetime(2026, 12, 25): ["First"], datetime(2026, 12, 17): ["Second"]}


def test_title_is_ignored() -> None:
    assert parse_changes("Title\n\n12/25/26\tNote\n") == {datetime(2026, 12, 25): ["Note"]}


def test_continuation_lines() -> None:
    changes = parse_changes("12/17/26\tFirst line\n\t\tsecond line  \n\n\t\tthird line\n12/12/26\tOther\n")

    assert changes == {
        datetime(2026, 12, 17): ["First line", "second line", "third line"],
        datetime(2026, 12, 12): ["Other"]}


@pytest.mark.parametrize("date, expected", [
    ("1/2/26", datetime(2026, 1, 2)),
    ("01/02/26", datetime(2026, 1, 2)),
    ("02/29/24", datetime(2024, 2, 29)),
    ("12/31/99", datetime(1999, 12, 31)),
])
def test_date_formats(date: str, expected: datetime) -> None:
    assert parse_changes(f"{date}\tNote\n") == {expected: ["Note"]}


def test_only_first_tab_separates_date_and_note() -> None:
    assert parse_changes("12/25/26\tA\tB\n") == {datetime(2026, 12, 25): ["A\tB"]}


def test_date_without_tab_is_part_of_the_note() -> None:
    changes = parse_changes("12/25/26\tFix bug reported on\n12/20/26 by a user\n")

    assert changes == {datetime(2026, 12, 25): ["Fix bug reported on", "12/20/26 by a user"]}


@pytest.mark.parametrize("date", ["13/01/26", "02/30/26", "00/10/26"])
def test_entry_with_impossible_date_is_skipped(date: str) -> None:
    changes = parse_changes(f"12/25/26\tBefore\n{date}\tSkipped\n\t\talso skipped\n12/12/26\tAfter\n")

    assert changes == {datetime(2026, 12, 25): ["Before"], datetime(2026, 12, 12): ["After"]}


def test_official_version_file() -> None:
    with open(VERSION_PATH, errors="ignore") as fp:
        changes, tags = parse_version(fp)

    # No check of the text, because the author sometimes edits old entries.
    assert len(changes) > 2600
    assert len(tags) > 500
    assert all(re.fullmatch(r"[\d.]+", tag) for tag in tags.values())


@pytest.mark.parametrize("line", ["v. 14.4.6", "v. 14.4.6.", "v.14.4.6", "v. 14.4.6\t"])
def test_version_of_the_entry_above(line: str) -> None:
    changes, tags = parse_version(io.StringIO(f"12/25/26\tNote\n{line}\n12/17/26\tOther\n"))

    assert tags == {datetime(2026, 12, 25): "14.4.6"}
    assert changes == {datetime(2026, 12, 25): ["Note"], datetime(2026, 12, 17): ["Other"]}


def test_text_after_version_continues_the_note() -> None:
    changes, tags = parse_version(io.StringIO("12/25/26\tFirst line\nv. 8.98\t\tsecond line\n\t\tthird line\n"))

    assert tags == {datetime(2026, 12, 25): "8.98"}
    assert changes == {datetime(2026, 12, 25): ["First line", "second line", "third line"]}


def test_version_of_another_software_is_part_of_the_note() -> None:
    changes, tags = parse_version(io.StringIO("12/25/26\tInstall\n\t\tv. 2.46 of the OMNI driver.\n"))

    assert tags == {}
    assert changes == {datetime(2026, 12, 25): ["Install", "v. 2.46 of the OMNI driver."]}


@pytest.mark.parametrize("text", ["v. 14.4.6\n", "12/25/26\tNote\n13/01/26\tSkipped\nv. 14.4.6\n"])
def test_version_without_valid_entry_is_ignored(text: str) -> None:
    assert parse_version(io.StringIO(text))[1] == {}


def test_repeated_date_keeps_all_notes_and_newest_version() -> None:
    # The newest entries are at the top of the file.
    changes, tags = parse_version(io.StringIO(
        "01/26/26\tFirst\nv. 14.0.2\n01/26/26\tSecond\nv. 14.0.1\n"))

    assert changes == {datetime(2026, 1, 26): ["First", "Second"]}
    assert tags == {datetime(2026, 1, 26): "14.0.2"}


@pytest.mark.parametrize("prefix", ["12/12/2018\t", "12/12/18 \t"])
def test_other_date_formats_of_the_official_file(prefix: str) -> None:
    changes = parse_changes(f"12/25/18\tFirst\n{prefix}Second\n")

    assert changes == {datetime(2018, 12, 25): ["First"], datetime(2018, 12, 12): ["Second"]}


def test_date_alone_starts_an_entry() -> None:
    assert parse_changes("1/27/13\t\n\t\tNote\n") == {datetime(2013, 1, 27): ["Note"]}
