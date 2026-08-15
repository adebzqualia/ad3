from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any, Iterable

from .comparator import compare_country
from .html_report import write_country_report, write_global_report


DEFAULT_DATA_DIR = Path("data")


def _slugify(value: str) -> str:
    normalized = unicodedata.normalize("NFKD", value)
    ascii_text = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    slug = re.sub(r"[^a-z0-9]+", "-", ascii_text.casefold()).strip("-")
    return slug or "country"


def _json_dump(path: Path, payload: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2, default=str),
        encoding="utf-8",
    )


def _error_report(
    country: str,
    original: Path | None,
    returned: Path | None,
    message: str,
) -> dict[str, Any]:
    sample = {
        "cell": "",
        "kpi": "",
        "period": "",
        "expected": "Readable .xlsx original and returned files",
        "actual": message,
        "detail": "The pair could not be verified. It was not treated as a pass.",
    }
    group = {
        "category": "verification_error",
        "code": "pair_not_verifiable",
        "title": "Country workbook pair could not be verified",
        "severity": "critical",
        "count": 1,
        "sheet": "Workbook",
        "range": "",
        "summary": message,
        "samples": [sample],
        "omitted_count": 0,
    }
    return {
        "schema_version": 1,
        "country": country,
        "status": "INDETERMINATE",
        "integrity_status": "INDETERMINATE",
        "input_status": "INDETERMINATE",
        "original_file": str(original.resolve()) if original else "(not supplied)",
        "returned_file": str(returned.resolve()) if returned else "(not supplied)",
        "original_sha256": "",
        "returned_sha256": "",
        "kpi_sheet": "Not detected",
        "kpi_header_row": None,
        "kpi_input_columns": 0,
        "summary": {
            "finding_groups": 1,
            "primary_deviations": 0,
            "invalid_inputs": 0,
            "valid_changes": 0,
            "symptoms": 0,
            "verification_errors": 1,
        },
        "groups": [group],
        "invalid_input_groups": [],
        "valid_change_groups": [],
        "symptom_groups": [],
        "coverage_notes": [
            "No integrity conclusion was issued because this workbook pair could not be read and compared."
        ],
        "report_file": "",
    }


def _compare_safely(
    country: str,
    original: Path,
    returned: Path,
    sample_limit: int,
) -> dict[str, Any]:
    try:
        return compare_country(
            original,
            returned,
            country=country,
            sample_limit=sample_limit,
        )
    except Exception as exc:  # A bad country file must not abort the global report.
        return _error_report(country, original, returned, f"{exc.__class__.__name__}: {exc}")


def _unique_report_slug(country: str, used: set[str]) -> str:
    base = _slugify(country)
    slug = base
    counter = 2
    while slug in used:
        slug = f"{base}-{counter}"
        counter += 1
    used.add(slug)
    return slug


def write_report_bundle(reports: list[dict[str, Any]], output_dir: Path) -> None:
    output_dir = output_dir.resolve()
    country_dir = output_dir / "countries"
    data_dir = output_dir / "data"
    country_dir.mkdir(parents=True, exist_ok=True)
    data_dir.mkdir(parents=True, exist_ok=True)

    used_slugs: set[str] = set()
    for report in reports:
        slug = _unique_report_slug(report["country"], used_slugs)
        report["report_file"] = f"countries/{slug}.html"
        write_country_report(report, country_dir / f"{slug}.html", global_filename="../index.html")
        _json_dump(data_dir / f"{slug}.json", report)

    write_global_report(reports, output_dir / "index.html")
    _json_dump(
        data_dir / "global.json",
        {
            "schema_version": 1,
            "countries": reports,
        },
    )


def _xlsx_by_filename(directory: Path) -> dict[str, Path]:
    files: dict[str, Path] = {}
    for path in sorted(directory.iterdir(), key=lambda item: item.name.casefold()):
        if not path.is_file() or path.suffix.casefold() != ".xlsx":
            continue
        key = path.name.casefold()
        if key in files:
            raise ValueError(
                f"Duplicate case-insensitive .xlsx filename in {directory}: {path.name}"
            )
        files[key] = path
    return files


def _same_filename_pairs(
    sent_dir: Path,
    received_dir: Path,
) -> list[tuple[str, Path | None, Path | None]]:
    sent = _xlsx_by_filename(sent_dir)
    received = _xlsx_by_filename(received_dir)
    pairs: list[tuple[str, Path | None, Path | None]] = []
    for key in sorted(set(sent) | set(received)):
        sent_file = sent.get(key)
        received_file = received.get(key)
        display = (received_file or sent_file).stem if (received_file or sent_file) else key
        pairs.append((display, sent_file, received_file))
    return pairs


def _csv_pairs(csv_path: Path) -> list[tuple[str, Path | None, Path | None]]:
    pairs: list[tuple[str, Path | None, Path | None]] = []
    with csv_path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        fieldnames = set(reader.fieldnames or [])
        if {"country", "sent", "received"}.issubset(fieldnames):
            sent_column, received_column = "sent", "received"
        elif {"country", "original", "returned"}.issubset(fieldnames):
            sent_column, received_column = "original", "returned"
        else:
            raise ValueError(
                "Pairs CSV must contain country, sent, and received columns."
            )
        for row_number, row in enumerate(reader, start=2):
            country = (row.get("country") or "").strip()
            sent_text = (row.get(sent_column) or "").strip()
            received_text = (row.get(received_column) or "").strip()
            sent_file = (csv_path.parent / sent_text).resolve() if sent_text else None
            received_file = (
                (csv_path.parent / received_text).resolve() if received_text else None
            )
            fallback = received_file or sent_file
            pairs.append(
                (
                    country or (fallback.stem if fallback else f"CSV row {row_number}"),
                    sent_file,
                    received_file,
                )
            )
    return pairs


def _reports_from_pairs(
    pairs: Iterable[tuple[str, Path | None, Path | None]],
    sample_limit: int,
) -> list[dict[str, Any]]:
    reports: list[dict[str, Any]] = []
    for country, sent_file, received_file in pairs:
        if sent_file is None or received_file is None:
            missing = "sent" if sent_file is None else "received"
            reports.append(
                _error_report(
                    country,
                    sent_file,
                    received_file,
                    f"No matching {missing} workbook was found.",
                )
            )
        else:
            reports.append(
                _compare_safely(country, sent_file, received_file, sample_limit)
            )
    reports.sort(key=lambda item: item["country"].casefold())
    return reports


def _exit_code(reports: list[dict[str, Any]]) -> int:
    if any(report["status"] == "FAIL" for report in reports):
        return 1
    if any(report["status"] != "PASS" for report in reports):
        return 2
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pops-integrity",
        description="Compare received POPS .xlsx workbooks with the matching files from data/sent.",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    pair = subparsers.add_parser("pair", help="Compare one sent/received pair.")
    pair.add_argument("sent", type=Path)
    pair.add_argument("received", type=Path)
    pair.add_argument("--country", help="Country label; defaults to the received filename.")
    pair.add_argument("--output", type=Path, default=Path("reports"))
    pair.add_argument("--sample-limit", type=int, default=80)

    batch = subparsers.add_parser(
        "batch",
        help="Compare country files from data/sent and data/received (default).",
    )
    source = batch.add_mutually_exclusive_group(required=False)
    source.add_argument(
        "--pairs-csv",
        type=Path,
        help="CSV with country, sent, received columns; paths are relative to the CSV.",
    )
    source.add_argument(
        "--data-dir",
        type=Path,
        help="Root containing sent/ and received/ folders; defaults to ./data.",
    )
    source.add_argument(
        "--directories",
        nargs=2,
        metavar=("SENT_DIR", "RECEIVED_DIR"),
        type=Path,
        help="Override the sent and received directories.",
    )
    batch.add_argument("--output", type=Path, default=Path("reports"))
    batch.add_argument("--sample-limit", type=int, default=80)
    return parser


def main(argv: list[str] | None = None) -> None:
    arguments = list(sys.argv[1:] if argv is None else argv)
    if not arguments:
        arguments = ["batch"]
    elif arguments[0].startswith("-") and arguments[0] not in {"-h", "--help"}:
        arguments.insert(0, "batch")
    args = build_parser().parse_args(arguments)
    if args.sample_limit < 1:
        raise SystemExit("--sample-limit must be at least 1")

    if args.command == "pair":
        country = args.country or args.received.stem
        reports = [_compare_safely(country, args.sent, args.received, args.sample_limit)]
        output = args.output
    else:
        if args.pairs_csv:
            pairs = _csv_pairs(args.pairs_csv.resolve())
        else:
            if args.directories:
                sent_dir, received_dir = (path.resolve() for path in args.directories)
            else:
                data_dir = (args.data_dir or DEFAULT_DATA_DIR).resolve()
                sent_dir, received_dir = data_dir / "sent", data_dir / "received"
            if not sent_dir.is_dir() or not received_dir.is_dir():
                raise SystemExit(
                    "Expected workbook folders were not found. Create both "
                    f"'{sent_dir}' and '{received_dir}'."
                )
            pairs = _same_filename_pairs(sent_dir, received_dir)
        reports = _reports_from_pairs(pairs, args.sample_limit)
        output = args.output

    if not reports:
        raise SystemExit("No .xlsx workbook pairs were found.")
    write_report_bundle(reports, output)
    print(f"Wrote {len(reports)} country report(s) and global dashboard to {(output / 'index.html').resolve()}")
    raise SystemExit(_exit_code(reports))


if __name__ == "__main__":
    main()
