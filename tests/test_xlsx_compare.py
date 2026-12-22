"""Regression tests for comparison accuracy and safe report publication."""

import os
import sys
from contextlib import ExitStack
from functools import partial
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock
from xml.etree import ElementTree
from zipfile import ZipFile

import pandas as pd
import pytest
from mininterface import Mininterface, run
from mininterface._lib.form_dict import dataclass_to_tagdict
from mininterface.tag import PathTag
from openpyxl import Workbook, load_workbook
from pandas.io.excel._openpyxl import OpenpyxlWriter

import xlsx_compare as app


@pytest.fixture(autouse=True)
def noninteractive_cli(monkeypatch):
    """Parse real CLI arguments without opening a GUI or using saved configuration."""
    monkeypatch.setattr(
        app,
        "run",
        partial(run, interface=Mininterface, config_file=False, ask_for_missing=False),
    )


def make_workbook(path, sheets):
    """Create small inputs without relying on private workbooks."""
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name, cells in sheets.items():
        sheet = workbook.create_sheet(name)
        for coordinate, value in cells.items():
            sheet[coordinate] = value
    workbook.save(path)
    workbook.close()
    return path


def run_cli(monkeypatch, left, right, output, *options):
    """Run the real CLI entrypoint with controlled arguments."""
    monkeypatch.setattr(sys, "argv", ["xlsx_compare.py", str(left), str(right), str(output), *options])
    return app.main()


def make_cached_workbook(path, formulas, cached_values):
    """Insert synthetic cached results into formula cells without running Excel."""
    make_workbook(path, {"Sheet": formulas})
    with ZipFile(path) as archive:
        contents = {name: archive.read(name) for name in archive.namelist()}
    namespace = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    worksheet = ElementTree.fromstring(contents["xl/worksheets/sheet1.xml"])
    for cell in worksheet.iter(f"{namespace}c"):
        if cell.get("r") not in cached_values:
            continue
        data_type, value = cached_values[cell.get("r")]
        cell.set("t", data_type)
        cached = cell.find(f"{namespace}v")
        assert cached is not None
        if value is None:
            cell.remove(cached)
        else:
            cached.text = value
    contents["xl/worksheets/sheet1.xml"] = ElementTree.tostring(worksheet)
    with ZipFile(path, "w") as archive:
        for name, content in contents.items():
            archive.writestr(name, content)
    return path


def summary_rows(workbook):
    """Index summary rows by their original sheet names."""
    return {row[0]: row[1:] for row in workbook["COMPARISON"].iter_rows(min_row=5, values_only=True)}


@pytest.mark.parametrize(
    "comparison",
    [
        pytest.param(
            (
                {"Sheet": {"A1": "left"}},
                {"Other": {}},
                [f"{app.Colors.YELLOW}[ONLY]{app.Colors.RESET} ... only in file1"],
            ),
            id="only-left",
        ),
        pytest.param(
            (
                {"Other": {}},
                {"Sheet": {"A1": "right"}},
                [f"{app.Colors.YELLOW}[ONLY]{app.Colors.RESET} ... only in file2"],
            ),
            id="only-right",
        ),
        pytest.param(
            (
                {"Sheet": {"A1": "same"}},
                {"Sheet": {"A1": "same"}},
                [
                    f"{app.Colors.GREEN}[COMPARE]{app.Colors.RESET} Comparing sheet: Sheet",
                    f"{app.Colors.BLUE}[SAME]{app.Colors.RESET} ... no difference",
                ],
            ),
            id="identical",
        ),
        pytest.param(
            (
                {"Sheet": {"A1": "old"}},
                {"Sheet": {"A1": "new"}},
                [f"{app.Colors.GREEN}[COMPARE]{app.Colors.RESET} Comparing sheet: Sheet"],
            ),
            id="different",
        ),
    ],
)
def test_sheet_status_markers(comparison, tmp_path, monkeypatch, capsys):
    """Color only applicable markers and reset before the readable message text."""
    left_sheets, right_sheets, expected_lines = comparison
    left = make_workbook(tmp_path / "left.xlsx", left_sheets)
    right = make_workbook(tmp_path / "right.xlsx", right_sheets)
    output = tmp_path / "report.xlsx"

    assert run_cli(monkeypatch, left, right, output, "--sheets", "Sheet") == 0

    lines = capsys.readouterr().out.splitlines()
    markers = ("[ONLY]", "[COMPARE]", "[SAME]")
    assert [line for line in lines if any(marker in line for marker in markers)] == expected_lines
    assert f"{app.Colors.CYAN}Processing sheet: Sheet{app.Colors.RESET}" in lines
    if f"{app.Colors.GREEN}[COMPARE]{app.Colors.RESET} Comparing sheet: Sheet" in expected_lines:
        assert lines.index(expected_lines[0]) < lines.index("Shape of File1 (Sheet): (1, 1)")
    if left_sheets.get("Sheet") == {"A1": "old"}:
        assert f"{app.Colors.RED}1 difference found{app.Colors.RESET}" in lines
        assert f"{app.Colors.RED}... some difference{app.Colors.RESET}" in lines


@pytest.mark.parametrize(
    "left_rows, right_rows, expected_rows",
    [
        pytest.param([[1, " text ", None]], [["1", "text", ""]], [[None, None, None]], id="identical"),
        pytest.param(
            [["a", "b"], ["c", "d"]],
            [["a", "b"], ["c", "new"]],
            [[None, None], [None, "d -> new"]],
            id="sparse",
        ),
        pytest.param(
            [["a", "b"], ["c", "=1+1"]],
            [["A", "B"], ["C", "=2"]],
            [["a -> A", "b -> B"], ["c -> C", "=1+1 -> =2"]],
            id="fully-changed",
        ),
        pytest.param(
            [["left"], ["tail"]],
            [["right", "extra", "third"]],
            [["left -> right", " -> extra", " -> third"], ["tail -> ", None, None]],
            id="unequal-dimensions",
        ),
        pytest.param([], [], [], id="both-empty"),
        pytest.param([], [["new"]], [[" -> new"]], id="left-empty"),
        pytest.param([["old"]], [], [["old -> "]], id="right-empty"),
        pytest.param(
            [[None, float("nan"), pd.NA, False, 0, 3.5, " NA ", "NULL", "N/A", " =1+1 "]],
            [["", "", "", "False", "0", "3.5", "", None, "N/A", "=2"]],
            [[None, None, None, None, None, None, "NA -> ", "NULL -> ", None, "=1+1 -> =2"]],
            id="mixed-values",
        ),
    ],
)
def test_vectorized_comparison_preserves_cells_and_counts(left_rows, right_rows, expected_rows, capsys):
    """Keep normalized values, coordinates, inputs, and console counts unchanged."""
    left = pd.DataFrame(left_rows, dtype=object)
    right = pd.DataFrame(right_rows, dtype=object)
    originals = (left.copy(deep=True), right.copy(deep=True))
    expected = pd.DataFrame(
        [[float("nan") if value is None else value for value in row] for row in expected_rows], dtype=object
    )

    actual = app.compare_dataframes_cell_by_cell(left, right, "Sheet")

    pd.testing.assert_frame_equal(actual, expected)
    pd.testing.assert_frame_equal(left, originals[0])
    pd.testing.assert_frame_equal(right, originals[1])
    expected_log = (
        f"Shape of File1 (Sheet): {left.shape}\n"
        f"Shape of File2 (Sheet): {right.shape}\n"
        f"Size rows: {expected.shape[0]} cols: {expected.shape[1]}\n"
    )
    count = sum(value is not None for row in expected_rows for value in row)
    if count:
        expected_log += f"{app.Colors.RED}{count} difference found{app.Colors.RESET}\n"
    assert capsys.readouterr().out == expected_log


@pytest.mark.parametrize("shape", [(0, 3), (2, 0)])
def test_vectorized_comparison_preserves_empty_axes(shape):
    """Preserve explicit empty row or column dimensions and object dtypes."""
    left = pd.DataFrame(index=range(shape[0]), columns=range(shape[1]), dtype=object)
    actual = app.compare_dataframes_cell_by_cell(left, pd.DataFrame(), "Empty")
    pd.testing.assert_frame_equal(actual, left)


@pytest.mark.parametrize("literal", ["NA", "NULL", "N/A"])
def test_literal_missing_value_strings(tmp_path, monkeypatch, literal):
    """Distinguish literal missing-value strings from empty cells."""
    left = make_workbook(tmp_path / "left.xlsx", {"Sheet": {"A1": literal}})
    right = make_workbook(tmp_path / "right.xlsx", {"Sheet": {}})
    output = tmp_path / "report.xlsx"
    assert run_cli(monkeypatch, left, right, output) == 0
    workbook = load_workbook(output)
    try:
        assert workbook["df-Sheet"]["A1"].value == f"{literal} -> "
        assert summary_rows(workbook)["Sheet"] == ("Differences found", "df-Sheet")
    finally:
        workbook.close()


def test_formulas_dimensions_coordinates_and_unique_sheets(tmp_path, monkeypatch):
    """Preserve formulas, coordinates, unique sheets, and summary formatting."""
    left = make_workbook(
        tmp_path / "left.xlsx",
        {
            "Sheet": {"A1": "=1+1"},
            "OnlyLeft": {},
            "Empty": {},
        },
    )
    right = make_workbook(
        tmp_path / "right.xlsx",
        {
            "Sheet": {"A1": "=2+2", "C3": "new"},
            "OnlyRight": {},
            "Empty": {},
        },
    )
    output = tmp_path / "report.xlsx"
    assert run_cli(monkeypatch, left, right, output) == 0
    workbook = load_workbook(output)
    try:
        assert workbook["df-Sheet"]["A1"].value == "=1+1 -> =2+2"
        assert workbook["df-Sheet"]["A1"].data_type == "s"
        assert workbook["df-Sheet"]["C3"].value == " -> new"
        assert workbook["df-Sheet"]["B2"].value is None
        summary = summary_rows(workbook)
        assert summary["Empty"][0] == "No differences"
        assert summary["OnlyLeft"][0] == "Only in file1"
        assert summary["OnlyRight"][0] == "Only in file2"
        summary_sheet = workbook["COMPARISON"]
        assert [cell.value for cell in summary_sheet[1]] == [
            "Sheet Name",
            "Status",
            "Difference Sheet",
        ]
        for cell in summary_sheet[1]:
            assert cell.font.bold
            assert cell.alignment.horizontal == "center"
            assert cell.alignment.vertical == "top"
            for side in (
                cell.border.left,
                cell.border.right,
                cell.border.top,
                cell.border.bottom,
            ):
                assert side.style == "thin"
        for row in summary_sheet.iter_rows(min_row=2):
            assert all(not cell.has_style for cell in row)
        for row in workbook["df-Sheet"]:
            assert all(not cell.has_style for cell in row)
    finally:
        workbook.close()


def test_identical_values_and_whitespace(tmp_path, monkeypatch):
    """Ignore surrounding whitespace and omit unchanged difference sheets."""
    left = make_workbook(tmp_path / "left.xlsx", {"Sheet": {"A1": "  text\t", "B2": 42}})
    right = make_workbook(tmp_path / "right.xlsx", {"Sheet": {"A1": "text", "B2": 42}})
    output = tmp_path / "report.xlsx"
    assert run_cli(monkeypatch, left, right, output) == 0
    workbook = load_workbook(output)
    try:
        assert workbook.sheetnames == ["COMPARISON"]
        assert summary_rows(workbook)["Sheet"][0] == "No differences"
    finally:
        workbook.close()


def test_report_names_and_all_formula_like_text(tmp_path, monkeypatch):
    """Disambiguate truncated names and keep formula-like report values as text."""
    names = ["A" * 28 + "One", "A" * 28 + "Two", "=1+1"]
    monkeypatch.chdir(tmp_path)
    left = make_workbook(Path("=left.xlsx"), {name: {"A1": "=old"} for name in names})
    right = make_workbook(Path("=right.xlsx"), {name: {"A1": "=new"} for name in names})
    output = Path("report.xlsx")
    assert run_cli(monkeypatch, left, right, output) == 0
    workbook = load_workbook(output)
    try:
        rows = summary_rows(workbook)
        reports = [rows[name][1] for name in names]
        assert len({name.casefold() for name in reports}) == 3
        assert all(len(name) <= 31 for name in reports)
        for report in reports:
            assert workbook[report]["A1"].value == "=old -> =new"
        assert workbook["COMPARISON"]["B2"].value == "=left.xlsx"
        assert workbook["COMPARISON"]["B3"].value == "=right.xlsx"
        for sheet in workbook:
            assert all(cell.data_type != "f" for row in sheet for cell in row)
    finally:
        workbook.close()


def test_report_names_are_case_insensitive(tmp_path):
    """Allocate distinct report names when source names differ only in case."""
    with pd.ExcelWriter(tmp_path / "report.xlsx", engine="openpyxl") as writer:
        first = app.save_differences_to_excel(writer, "Alpha", pd.DataFrame([["first"]]))
        second = app.save_differences_to_excel(writer, "alpha", pd.DataFrame([["second"]]))
        assert first.casefold() != second.casefold()
        assert writer.book[first]["A1"].value == "first"
        assert writer.book[second]["A1"].value == "second"


@pytest.mark.parametrize("target", ["left", "right", "alias", "hardlink"])
def test_output_cannot_replace_input(tmp_path, monkeypatch, target):
    """Reject input paths and aliases without modifying either workbook."""
    left = make_workbook(tmp_path / "left.xlsx", {"Sheet": {"A1": "left"}})
    right = make_workbook(tmp_path / "right.xlsx", {"Sheet": {"A1": "right"}})
    before = (left.read_bytes(), right.read_bytes())
    (tmp_path / "subdir").mkdir()
    output = {
        "left": left,
        "right": right,
        "alias": tmp_path / "subdir" / ".." / "left.xlsx",
    }.get(target)
    if target == "hardlink":
        output = tmp_path / "link.xlsx"
        try:
            os.link(left, output)
        except OSError as error:
            pytest.skip(f"Hard links unavailable: {error}")
    assert run_cli(monkeypatch, left, right, output) == 1
    assert (left.read_bytes(), right.read_bytes()) == before
    assert not list(tmp_path.glob(".xlsx-compare-*"))


@pytest.mark.parametrize(
    "selection",
    [
        ("",),
        ("   ",),
        ("Sheet", ""),
        ("Missing",),
        ("Sheet", "Missing"),
        ("Sheet,Missing",),
    ],
)
def test_invalid_sheet_selections_preserve_output(tmp_path, monkeypatch, selection):
    """Reject invalid selections without replacing an existing report."""
    left = make_workbook(tmp_path / "left.xlsx", {"Sheet": {}})
    right = make_workbook(tmp_path / "right.xlsx", {"Sheet": {}})
    output = tmp_path / "report.xlsx"
    output.write_bytes(b"existing report")
    assert run_cli(monkeypatch, left, right, output, "--sheets", *selection) == 1
    assert output.read_bytes() == b"existing report"
    assert not list(tmp_path.glob(".xlsx-compare-*"))


def test_selection_order_and_deduplication(tmp_path, monkeypatch):
    """Compare each selected sheet once in the requested order."""
    left = make_workbook(tmp_path / "left.xlsx", {"A": {}, "B": {}})
    right = make_workbook(tmp_path / "right.xlsx", {"A": {}, "B": {}})
    output = tmp_path / "report.xlsx"
    assert run_cli(monkeypatch, left, right, output, "--sheets", " B ", "A", "B") == 0
    workbook = load_workbook(output)
    try:
        assert list(summary_rows(workbook)) == ["B", "A"]
    finally:
        workbook.close()


def track_resources(monkeypatch):
    """Track workbook closure and all input/output streams through public methods."""
    tracked = SimpleNamespace(opened=[], closed=[], streams=[])
    real_load = app.load_workbook
    real_writer = app.pd.ExcelWriter

    def tracked_load(*args, **kwargs):
        tracked.streams.append(args[0])
        workbook = real_load(*args, **kwargs)
        tracked.opened.append(workbook)
        real_close = workbook.close

        def tracked_close():
            real_close()
            tracked.closed.append(workbook)

        monkeypatch.setattr(workbook, "close", tracked_close)
        return workbook

    def tracked_writer(stream, **kwargs):
        tracked.streams.append(stream)
        return real_writer(stream, **kwargs)

    monkeypatch.setattr(app, "load_workbook", tracked_load)
    monkeypatch.setattr(app.pd, "ExcelWriter", tracked_writer)
    return tracked


def simulate_failure(monkeypatch, failure, left, right):
    """Inject an input, comparison, save, or publication failure."""

    def fail(*_args, **_kwargs):
        raise OSError("simulated failure")

    if failure == "missing":
        left.unlink()
    elif failure == "corrupt":
        right.write_bytes(b"not an Excel archive")
    elif failure == "xml":
        with ZipFile(right) as archive:
            contents = {name: archive.read(name) for name in archive.namelist()}
        contents["xl/worksheets/sheet1.xml"] = b"<worksheet"
        with ZipFile(right, "w") as archive:
            for name, content in contents.items():
                archive.writestr(name, content)
    elif failure == "save":
        monkeypatch.setattr(OpenpyxlWriter, "_save", fail)
    elif failure == "replace":
        monkeypatch.setattr(app.os, "replace", fail)
    elif failure == "compare":
        monkeypatch.setattr(app, "compare_dataframes_cell_by_cell", fail)


@pytest.mark.parametrize("cached_values", [False, True])
@pytest.mark.parametrize("failure", ["success", "missing", "corrupt", "xml", "save", "replace", "compare"])
def test_failures_close_resources_and_preserve_report(tmp_path, monkeypatch, capsys, failure, cached_values):
    """Close resources on every exit and preserve existing reports on failure."""
    left = make_workbook(tmp_path / "left.xlsx", {"Sheet": {"A1": "left"}})
    right = make_workbook(tmp_path / "right.xlsx", {"Sheet": {"A1": "right"}})
    output = tmp_path / "report.xlsx"
    output.write_bytes(b"existing report")
    tracked = track_resources(monkeypatch)
    simulate_failure(monkeypatch, failure, left, right)
    options = ("--cached-values",) if cached_values else ()
    assert run_cli(monkeypatch, left, right, output, *options) == (0 if failure == "success" else 1)
    error = capsys.readouterr().err
    assert ("Error:" in error) == (failure != "success")
    if failure == "missing":
        assert str(left.resolve()) in error
        assert "working directory" in error
    if failure == "success":
        assert output.read_bytes() != b"existing report"
    else:
        assert output.read_bytes() == b"existing report"
    assert tracked.closed == list(reversed(tracked.opened))
    assert all(stream.closed for stream in tracked.streams)
    assert not list(tmp_path.glob(".xlsx-compare-*"))


def expected_sheet_differences(inputs, name):
    """Compute expected changed cells independently of the application helpers."""
    values = [list(source[name].iter_rows(values_only=True)) for source in inputs]
    expected = {}
    for i in range(max(map(len, values))):
        pair = [data[i] if i < len(data) else () for data in values]
        for j in range(max(map(len, pair))):
            cells = [row[j] if j < len(row) else None for row in pair]
            texts = ["" if value is None else str(value).strip() for value in cells]
            if texts[0] != texts[1]:
                expected[(i + 1, j + 1)] = f"{texts[0]} -> {texts[1]}"
    return expected


def assert_report_sheet(workbook, inputs, name, summary):
    """Verify the summary status and changed cells for one example sheet."""
    status, report = summary
    if name not in inputs[0].sheetnames:
        assert status == "Only in file2"
    elif name not in inputs[1].sheetnames:
        assert status == "Only in file1"
    else:
        expected = expected_sheet_differences(inputs, name)
        assert status == ("Differences found" if expected else "No differences")
        if expected:
            actual = {
                (cell.row, cell.column): cell.value
                for row in workbook[report]
                for cell in row
                if cell.value is not None
            }
            assert actual == expected


def test_example_report(tmp_path, monkeypatch):
    """Match the bundled example report against independently computed differences."""
    root = Path(__file__).resolve().parents[1]
    left, right = root / "examples/a.xlsx", root / "examples/b.xlsx"
    output = tmp_path / "example-report.xlsx"
    assert run_cli(monkeypatch, left, right, output) == 0
    workbook = load_workbook(output)
    inputs = [load_workbook(path, read_only=True, data_only=False) for path in (left, right)]
    try:
        rows = summary_rows(workbook)
        assert set(rows) == set(inputs[0].sheetnames) | set(inputs[1].sheetnames)
        for name, summary in rows.items():
            assert_report_sheet(workbook, inputs, name, summary)
    finally:
        workbook.close()
        for source in inputs:
            source.close()


@pytest.mark.parametrize(
    "arguments, expected_output, expected_sheets",
    [
        (["a.xlsx", "b.xlsx"], "comparison_output.xlsx", []),
        (["a.xlsx", "b.xlsx", "c1.xlsx"], "c1.xlsx", []),
        (
            ["a.xlsx", "b.xlsx", "c1.xlsx", "--sheets", "Sheet1", "Sheet2"],
            "c1.xlsx",
            ["Sheet1", "Sheet2"],
        ),
    ],
)
@pytest.mark.parametrize("cached_values", [False, True])
def test_positional_output(arguments, expected_output, expected_sheets, cached_values):
    """Parse real CLI arguments without opening an interactive interface."""
    env = run(
        app.Env,
        interface=Mininterface,
        config_file=False,
        ask_for_missing=False,
        args=arguments + (["--cached-values"] if cached_values else []),
    ).env

    assert env.file1 == Path("a.xlsx")
    assert env.file2 == Path("b.xlsx")
    assert env.output == Path(expected_output)
    tag = dataclass_to_tagdict(env)[""]["output"]
    assert isinstance(tag, PathTag)
    assert tag.save_as and tag.default_extension == ".xlsx"
    assert tag.val == env.output
    assert env.sheets == expected_sheets
    assert env.cached_values is cached_values


def test_save_as_output(tmp_path, monkeypatch):
    """Keep the original path on cancel and defer file creation until comparison."""
    pytest.importorskip("tkinter")
    dialogs = pytest.importorskip("mininterface._tk_interface.utils")
    env = app.Env(Path("a.xlsx"), Path("b.xlsx"))
    tags = dataclass_to_tagdict(env)[""]
    assert not tags["file1"].save_as and not tags["file2"].save_as
    selected = tmp_path / "new report.xlsx"
    dialog = Mock(side_effect=["", str(selected)])
    monkeypatch.setattr(dialogs, "asksaveasfilename", dialog)
    variable = Mock()
    variable.get.return_value = str(tmp_path / env.output)
    choose = dialogs.choose_file_handler(variable, tags["output"])

    choose()
    variable.set.assert_not_called()
    dialog.assert_called_once_with(
        title="Save As",
        initialdir=str(tmp_path),
        initialfile="comparison_output.xlsx",
        defaultextension=".xlsx",
        confirmoverwrite=True,
    )
    choose()
    variable.set.assert_called_once_with(str(selected))
    assert tags["output"].update(str(selected))
    assert env.output == selected
    assert not selected.exists()


@pytest.mark.parametrize("output_name", [None, "c1.xlsx"])
def test_main_writes_requested_report(tmp_path, monkeypatch, output_name):
    """Write a real report using the default or an explicit output path."""
    for filename, value in (("a.xlsx", "old"), ("b.xlsx", "new")):
        workbook = Workbook()
        workbook.active.title = "Sheet1"
        workbook.active["A1"] = value
        workbook.save(tmp_path / filename)
        workbook.close()

    monkeypatch.chdir(tmp_path)
    arguments = ["xlsx_compare.py", "a.xlsx", "b.xlsx"]
    if output_name is not None:
        arguments.append(output_name)
    monkeypatch.setattr(sys, "argv", arguments)
    monkeypatch.setattr(
        app,
        "run",
        partial(run, interface=Mininterface, config_file=False, ask_for_missing=False),
    )

    with ExitStack() as resources:

        def open_input(*args, **kwargs):
            workbook = load_workbook(*args, **kwargs)
            resources.callback(workbook.close)
            return workbook

        monkeypatch.setattr(app, "load_workbook", open_input)
        app.main()

    output_path = tmp_path / (output_name or "comparison_output.xlsx")
    assert output_path.is_file()
    report = load_workbook(output_path)
    try:
        assert report.sheetnames == ["df-Sheet1", "COMPARISON"]
        assert report["df-Sheet1"]["A1"].value == "old -> new"
        assert report["COMPARISON"]["A5"].value == "Sheet1"
        assert report["COMPARISON"]["B5"].value == "Differences found"
    finally:
        report.close()


@pytest.mark.parametrize("sheet_name", ["Sheet 2", "Sheet,1"])
def test_sheet_names_with_spaces_or_commas(tmp_path, monkeypatch, sheet_name):
    """Treat each CLI list item as one sheet name, including spaces and commas."""
    left = make_workbook(tmp_path / "left.xlsx", {sheet_name: {}, "Other": {}})
    right = make_workbook(tmp_path / "right.xlsx", {sheet_name: {}, "Other": {}})
    output = tmp_path / "report.xlsx"
    assert run_cli(monkeypatch, left, right, output, "--sheets", sheet_name) == 0
    workbook = load_workbook(output)
    try:
        assert list(summary_rows(workbook)) == [sheet_name]
    finally:
        workbook.close()


@pytest.mark.parametrize("cached_values", [False, True])
@pytest.mark.parametrize(
    "comparison",
    [
        (("=1+1", "=2"), (("n", "2"), ("n", "2")), None),
        (("=1+1", "=1+1"), (("n", "2"), ("n", "3")), "2 -> 3"),
        (("=1-1", "=0"), (("n", "0"), ("n", "0")), None),
        (("=1-1", "=1"), (("n", "0"), ("n", "1")), "0 -> 1"),
        (("=FALSE()", "=FALSE()"), (("b", "0"), ("b", "0")), None),
        (("=FALSE()", "=TRUE()"), (("b", "0"), ("b", "1")), "False -> True"),
        (('=""', '=""'), (("str", ""), ("str", "")), None),
        (('=""', '="text"'), (("str", ""), ("str", "text")), " -> text"),
        (('="  text "', '="text"'), (("str", "  text "), ("str", "text")), None),
        (('="NA"', '=""'), (("str", "NA"), ("str", "")), "NA -> "),
        (('="=old"', '="=new"'), (("str", "=old"), ("str", "=new")), "=old -> =new"),
    ],
)
def test_formula_comparison_modes(tmp_path, monkeypatch, cached_values, comparison):
    """Compare actual formula expressions or cached results and keep output literal."""
    formulas, caches, cached_difference = comparison
    left = make_cached_workbook(tmp_path / "left.xlsx", {"C3": formulas[0]}, {"C3": caches[0]})
    right = make_cached_workbook(tmp_path / "right.xlsx", {"C3": formulas[1]}, {"C3": caches[1]})
    original_inputs = (left.read_bytes(), right.read_bytes())
    output = tmp_path / "report.xlsx"
    options = ("--cached-values",) if cached_values else ()
    assert run_cli(monkeypatch, left, right, output, *options) == 0
    assert (left.read_bytes(), right.read_bytes()) == original_inputs
    expected = cached_difference if cached_values else None
    if not cached_values and formulas[0] != formulas[1]:
        expected = f"{formulas[0]} -> {formulas[1]}"
    with app.open_workbook(output) as workbook:
        if expected is None:
            assert summary_rows(workbook)["Sheet"] == ("No differences", None)
            assert workbook.sheetnames == ["COMPARISON"]
        else:
            assert summary_rows(workbook)["Sheet"] == ("Differences found", "df-Sheet")
            assert workbook["df-Sheet"]["C3"].value == expected
            assert workbook["df-Sheet"]["C3"].data_type == "s"


@pytest.mark.parametrize("missing_input", [0, 1])
@pytest.mark.parametrize("missing_value", [None, ""])
def test_missing_cached_result_preserves_report(tmp_path, monkeypatch, capsys, missing_input, missing_value):
    """Reject mixed available/missing caches before output creation and close inputs."""
    paths = [tmp_path / "left.xlsx", tmp_path / "right.xlsx"]
    for index, path in enumerate(paths):
        cache = missing_value if index == missing_input else "4"
        make_cached_workbook(path, {"A1": "=1+1", "C3": "=2+2"}, {"A1": ("n", "2"), "C3": ("n", cache)})
    original_inputs = [path.read_bytes() for path in paths]
    output = tmp_path / "report.xlsx"
    output.write_bytes(b"existing report")
    tracked = track_resources(monkeypatch)

    def reject_output_creation(*_args, **_kwargs):
        pytest.fail("Missing cache must be detected before creating temporary output")

    monkeypatch.setattr(app, "NamedTemporaryFile", reject_output_creation)
    assert run_cli(monkeypatch, *paths, output, "--cached-values") == 1
    error = capsys.readouterr().err
    assert "Missing cached formula result" in error
    assert str(paths[missing_input].resolve()) in error
    assert "sheet 'Sheet', cell C3" in error
    assert "Recalculate and save" in error
    assert "--cached-values" in error
    assert output.read_bytes() == b"existing report"
    assert [path.read_bytes() for path in paths] == original_inputs
    assert tracked.closed == list(reversed(tracked.opened))
    assert all(stream.closed for stream in tracked.streams)
    assert not list(tmp_path.glob(".xlsx-compare-*"))


def test_cached_values_ignore_uncompared_sheets(tmp_path, monkeypatch):
    """Allow missing caches on unselected sheets and sheets present in only one input."""
    left = make_workbook(
        tmp_path / "left.xlsx", {"Sheet": {"A1": "same"}, "Skipped": {"A1": "=1+1"}, "OnlyLeft": {"A1": "=1"}}
    )
    right = make_workbook(
        tmp_path / "right.xlsx", {"Sheet": {"A1": "same"}, "Skipped": {"A1": "=2+2"}, "OnlyRight": {"A1": "=2"}}
    )
    output = tmp_path / "report.xlsx"
    assert (
        run_cli(monkeypatch, left, right, output, "--cached-values", "--sheets", "Sheet", "OnlyLeft", "OnlyRight") == 0
    )
    with app.open_workbook(output) as workbook:
        assert summary_rows(workbook) == {
            "Sheet": ("No differences", None),
            "OnlyLeft": ("Only in file1", None),
            "OnlyRight": ("Only in file2", None),
        }
