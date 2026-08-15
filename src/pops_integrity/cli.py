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


def _same_stem_pairs(
    originals_dir: Path,
    returned_dir: Path,
) -> list[tuple[str, Path | None, Path | None]]:
    originals = {path.stem.casefold(): path for path in originals_dir.glob("*.xlsx")}
    returned = {path.stem.casefold(): path for path in returned_dir.glob("*.xlsx")}
    pairs: list[tuple[str, Path | None, Path | None]] = []
    for key in sorted(set(originals) | set(returned)):
        original = originals.get(key)
        return_file = returned.get(key)
        display = (return_file or original).stem if (return_file or original) else key
        pairs.append((display, original, return_file))
    return pairs


def _csv_pairs(csv_path: Path) -> list[tuple[str, Path | None, Path | None]]:
    pairs: list[tuple[str, Path | None, Path | None]] = []
    with csv_path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        required = {"country", "original", "returned"}
        if not reader.fieldnames or not required.issubset(reader.fieldnames):
            raise ValueError("Pairs CSV must contain country, original, and returned columns.")
        for row_number, row in enumerate(reader, start=2):
            country = (row.get("country") or "").strip()
            original_text = (row.get("original") or "").strip()
            returned_text = (row.get("returned") or "").strip()
            original = (csv_path.parent / original_text).resolve() if original_text else None
            returned = (csv_path.parent / returned_text).resolve() if returned_text else None
            fallback = returned or original
            pairs.append((country or (fallback.stem if fallback else f"CSV row {row_number}"), original, returned))
    return pairs


def _reports_from_pairs(
    pairs: Iterable[tuple[str, Path | None, Path | None]],
    sample_limit: int,
) -> list[dict[str, Any]]:
    reports: list[dict[str, Any]] = []
    for country, original, returned in pairs:
        if original is None or returned is None:
            missing = "original" if original is None else "returned"
            reports.append(
                _error_report(
                    country,
                    original,
                    returned,
                    f"No matching {missing} workbook was found.",
                )
            )
        else:
            reports.append(_compare_safely(country, original, returned, sample_limit))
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
        description="Compare returned POPS .xlsx workbooks with their exact country originals.",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    pair = subparsers.add_parser("pair", help="Compare one original/returned pair.")
    pair.add_argument("original", type=Path)
    pair.add_argument("returned", type=Path)
    pair.add_argument("--country", help="Country label; defaults to the returned filename.")
    pair.add_argument("--output", type=Path, default=Path("reports"))
    pair.add_argument("--sample-limit", type=int, default=80)

    batch = subparsers.add_parser("batch", help="Compare several country pairs.")
    source = batch.add_mutually_exclusive_group(required=True)
    source.add_argument(
        "--pairs-csv",
        type=Path,
        help="CSV with country, original, returned columns; paths are relative to the CSV.",
    )
    source.add_argument(
        "--directories",
        nargs=2,
        metavar=("ORIGINALS_DIR", "RETURNED_DIR"),
        type=Path,
        help="Pair .xlsx files by identical filename stem.",
    )
    batch.add_argument("--output", type=Path, default=Path("reports"))
    batch.add_argument("--sample-limit", type=int, default=80)
    return parser


def main(argv: list[str] | None = None) -> None:
    args = build_parser().parse_args(argv)
    if args.sample_limit < 1:
        raise SystemExit("--sample-limit must be at least 1")

    if args.command == "pair":
        country = args.country or args.returned.stem
        reports = [_compare_safely(country, args.original, args.returned, args.sample_limit)]
        output = args.output
    else:
        if args.pairs_csv:
            pairs = _csv_pairs(args.pairs_csv.resolve())
        else:
            originals_dir, returned_dir = (path.resolve() for path in args.directories)
            if not originals_dir.is_dir() or not returned_dir.is_dir():
                raise SystemExit("Both --directories paths must exist and be directories.")
            pairs = _same_stem_pairs(originals_dir, returned_dir)
        reports = _reports_from_pairs(pairs, args.sample_limit)
        output = args.output

    if not reports:
        raise SystemExit("No .xlsx workbook pairs were found.")
    write_report_bundle(reports, output)
    print(f"Wrote {len(reports)} country report(s) and global dashboard to {(output / 'index.html').resolve()}")
    raise SystemExit(_exit_code(reports))


if __name__ == "__main__":
    main()
