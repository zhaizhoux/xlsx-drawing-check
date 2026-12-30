"""Check the retention of worksheet drawings across an automated Excel edit."""

import argparse
import json
import sys
from dataclasses import asdict
from importlib.resources import files
from tempfile import TemporaryFile
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from defusedxml.common import DefusedXmlException

from .inspect import compare, inventory


def _no_edit(source):
    import openpyxl

    if isinstance(source, str) and not source.lower().endswith(".xlsx"):
        raise ValueError("the openpyxl probe accepts .xlsx templates")
    with TemporaryFile() as saved:
        try:
            book = openpyxl.load_workbook(source)
            try:
                book.save(saved)
            finally:
                book.close()
        except Exception as exc:
            raise ValueError(f"openpyxl could not round-trip this template: {exc}") from exc
        saved.seek(0)
        return inventory(saved), "openpyxl " + openpyxl.__version__


def main(argv=None):
    parser = argparse.ArgumentParser(prog="xlsx-drawing-check", description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    scan = commands.add_parser("inspect", help="list drawings on each worksheet")
    scan.add_argument("workbook")
    diff = commands.add_parser("compare", help="check that baseline drawings survive an edit")
    diff.add_argument("before")
    diff.add_argument("after")
    controls = diff.add_mutually_exclusive_group()
    controls.add_argument("--control", help="template saved without edits by the same writer")
    controls.add_argument(
        "--probe-openpyxl", action="store_true", help="generate a no-edit control"
    )
    probe = commands.add_parser("probe", help="preflight a template with the installed openpyxl")
    probe.add_argument("before")
    demo = commands.add_parser("demo", help="check the included real openpyxl round trip")
    for sub in (diff, demo, probe):
        sub.add_argument("--json", action="store_true")
    args = parser.parse_args(argv)
    try:
        if args.command == "inspect":
            items = inventory(args.workbook)
            print(json.dumps([asdict(key) | {"count": items[key]} for key in sorted(items)]))
            return 0
        if args.command == "demo":
            sample = files("xlsx_drawing_check").joinpath("samples")
            with (
                sample.joinpath("before.xlsx").open("rb") as a,
                sample.joinpath("after.xlsx").open("rb") as b,
            ):
                baseline = inventory(a)
                a.seek(0)
                control, writer = _no_edit(a)
                report = compare(baseline, inventory(b), control) | {"control_writer": writer}
        elif args.command == "probe":
            baseline = inventory(args.before)
            saved, writer = _no_edit(args.before)
            report = compare(baseline, saved) | {"control_writer": writer}
        else:
            baseline, edited = inventory(args.before), inventory(args.after)
            if args.probe_openpyxl:
                control, writer = _no_edit(args.before)
                report = compare(baseline, edited, control) | {"control_writer": writer}
            else:
                control = inventory(args.control) if args.control else None
                report = compare(baseline, edited, control)
    except (ValueError, OSError, BadZipFile, ParseError, DefusedXmlException, RuntimeError) as err:
        print(f"xlsx-drawing-check: {err}", file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps(report))
    else:
        print(f"Matched {report['matched']} of {report['before']} baseline drawing objects.")
        for row in report["missing"]:
            detail = ""
            if "also_missing_in_control" in row:
                detail = (
                    f" | also missing in control: {row['also_missing_in_control']}"
                    f" | only missing in edit: {row['only_missing_in_edit']}"
                )
            print(
                f"{row['sheet']} | {row['kind']} | {row['identity'] or '(count)'}"
                f" | {row['before']} -> {row['after']}{detail}"
            )
    return int(bool(report["missing"]) and args.command != "demo")
