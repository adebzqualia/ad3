"""Self-contained HTML reports for POPS workbook integrity checks.

The renderer deliberately has no template or front-end dependencies.  Report data may
originate in workbooks, so every value is escaped before it reaches the document and
no report value is interpolated into executable JavaScript.
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Mapping, Sequence
from html import escape
import json
from pathlib import Path
import re
from typing import Any
from urllib.parse import quote


_STATUS_ORDER = {
    "FAIL": 0,
    "INVALID": 0,
    "CRITICAL": 0,
    "INDETERMINATE": 1,
    "INCOMPLETE": 1,
    "WARNING": 1,
    "WARN": 1,
    "REVIEW": 1,
    "PASS": 2,
    "VALID": 2,
    "COMPLETE": 2,
}

_SEVERITY_ORDER = {
    "critical": 0,
    "high": 1,
    "error": 1,
    "medium": 2,
    "warning": 2,
    "warn": 2,
    "low": 3,
    "info": 4,
}


def _display(value: Any) -> str:
    """Return a compact, deterministic display value without marking it safe."""

    if value is None:
        return "\u2014"
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, (Mapping, list, tuple, set)):
        try:
            if isinstance(value, set):
                value = sorted(value, key=lambda item: str(item).casefold())
            return json.dumps(value, ensure_ascii=False, sort_keys=True, default=str)
        except (TypeError, ValueError):
            return str(value)
    return str(value)


def _text(value: Any) -> str:
    return escape(_display(value), quote=False)


def _attr(value: Any) -> str:
    return escape(_display(value), quote=True)


def _present(value: Any, fallback: str = "Not detected") -> str:
    if value is None or (isinstance(value, str) and not value.strip()):
        return fallback
    return _display(value)


def _local_href(value: Any, fallback: str = "#") -> str:
    """Make a safe local-document href.

    Reports are intentionally offline.  Blocking URI schemes also prevents a crafted
    report file value from becoming executable when a reader clicks it.
    """

    if value is None:
        return fallback
    raw = str(value).strip().replace("\\", "/")
    if (
        not raw
        or raw.startswith("//")
        or any(ord(char) < 32 for char in raw)
        or re.match(r"^[A-Za-z][A-Za-z0-9+.-]*:", raw)
    ):
        return fallback
    return quote(raw, safe="/._~-#?=&%")


def _items(value: Any) -> list[Any]:
    if value is None:
        return []
    if isinstance(value, Mapping):
        return list(value.values())
    if isinstance(value, Sequence) and not isinstance(value, (str, bytes, bytearray)):
        return list(value)
    return [value]


def _groups(value: Any) -> list[dict[str, Any]]:
    return [dict(item) for item in _items(value) if isinstance(item, Mapping)]


def _as_int(value: Any, fallback: int = 0) -> int:
    try:
        return max(0, int(value))
    except (TypeError, ValueError, OverflowError):
        return fallback


def _group_count(group: Mapping[str, Any]) -> int:
    samples = _items(group.get("samples"))
    return _as_int(group.get("count"), len(samples) or 1)


def _total_count(groups: Sequence[Mapping[str, Any]]) -> int:
    return sum(_group_count(group) for group in groups)


def _humanize(value: Any) -> str:
    label = re.sub(r"[_-]+", " ", str(value)).strip()
    label = re.sub(r"\s+", " ", label)
    if not label:
        return "Metric"
    label = label.title()
    replacements = {
        "Kpi": "KPI",
        "Sha256": "SHA-256",
        "Xlsx": "XLSX",
        "Id": "ID",
    }
    for source, target in replacements.items():
        label = re.sub(rf"\b{source}\b", target, label)
    return label


def _normal_status(value: Any) -> str:
    status = str(value or "Unknown").strip()
    return status.upper() if status else "UNKNOWN"


def _status_tone(value: Any) -> str:
    status = _normal_status(value)
    if status in {"PASS", "VALID", "COMPLETE", "OK", "CLEAN"}:
        return "pass"
    if status in {"FAIL", "FAILED", "INVALID", "CRITICAL", "ERROR"}:
        return "fail"
    if status in {
        "INDETERMINATE",
        "INCOMPLETE",
        "WARNING",
        "WARN",
        "REVIEW",
        "PARTIAL",
    }:
        return "warn"
    return "neutral"


def _severity(value: Any) -> str:
    severity = str(value or "info").strip().lower()
    return severity or "info"


def _severity_tone(value: Any) -> str:
    severity = _severity(value)
    if severity in {"critical", "high", "error"}:
        return "fail"
    if severity in {"medium", "warning", "warn"}:
        return "warn"
    if severity == "low":
        return "low"
    return "info"


def _status_badge(value: Any, *, label: str | None = None) -> str:
    status = _normal_status(value)
    badge_label = label or status
    return (
        f'<span class="status-badge status-{_status_tone(status)}">'
        f'<span class="status-dot" aria-hidden="true"></span>{_text(badge_label)}</span>'
    )


def _metric_card(label: str, value: Any, note: str = "", tone: str = "neutral") -> str:
    note_html = f'<span class="metric-note">{_text(note)}</span>' if note else ""
    return (
        f'<article class="metric-card metric-{_attr(tone)}">'
        f'<span class="metric-label">{_text(label)}</span>'
        f'<strong class="metric-value">{_text(value)}</strong>{note_html}</article>'
    )


def _summary_pairs(summary: Any) -> list[tuple[str, Any]]:
    if not isinstance(summary, Mapping):
        return []
    pairs: list[tuple[str, Any]] = []
    for key, value in summary.items():
        if isinstance(value, Mapping):
            for child_key, child_value in value.items():
                if isinstance(child_value, (Mapping, list, tuple, set)):
                    continue
                pairs.append((f"{_humanize(key)} \u00b7 {_humanize(child_key)}", child_value))
        elif isinstance(value, (list, tuple, set)):
            pairs.append((_humanize(key), len(value)))
        else:
            pairs.append((_humanize(key), value))
    return pairs


def _render_summary_counts(summary: Any) -> str:
    pairs = _summary_pairs(summary)
    if not pairs:
        return (
            '<div class="empty-inline">No additional summary metrics were provided.</div>'
        )
    visible = pairs[:16]
    cards = "".join(
        f'<div class="summary-item"><dt>{_text(label)}</dt><dd>{_text(value)}</dd></div>'
        for label, value in visible
    )
    remaining = len(pairs) - len(visible)
    tail = (
        f'<p class="summary-overflow">{remaining} additional metrics omitted from this overview.</p>'
        if remaining
        else ""
    )
    return f'<dl class="summary-grid">{cards}</dl>{tail}'


def _sample_rows(group: Mapping[str, Any]) -> str:
    samples = [sample for sample in _items(group.get("samples")) if isinstance(sample, Mapping)]
    if not samples:
        return '<p class="empty-inline">No cell-level samples are available for this group.</p>'

    columns = (
        ("cell", "Cell"),
        ("kpi", "KPI"),
        ("period", "Period"),
        ("expected", "Expected"),
        ("actual", "Returned"),
        ("detail", "Detail"),
    )
    rows: list[str] = []
    for sample in samples:
        cells: list[str] = []
        for key, _ in columns:
            value = sample.get(key)
            css_class = "value-cell" if key in {"expected", "actual"} else ""
            cells.append(f'<td class="{css_class}">{_text(value)}</td>')
        rows.append("<tr>" + "".join(cells) + "</tr>")
    headings = "".join(f'<th scope="col">{label}</th>' for _, label in columns)
    return (
        '<div class="sample-table-wrap"><table class="sample-table">'
        '<caption>Representative cell-level evidence</caption>'
        f'<thead><tr>{headings}</tr></thead><tbody>{"".join(rows)}</tbody></table></div>'
    )


def _render_group(group: Mapping[str, Any], kind: str) -> str:
    category = _present(group.get("category"), "Uncategorized")
    code = _present(group.get("code"), "UNSPECIFIED")
    title = _present(group.get("title"), "Workbook difference")
    severity = _severity(group.get("severity"))
    severity_tone = _severity_tone(severity)
    count = _group_count(group)
    sheet = _present(group.get("sheet"), "Multiple / workbook")
    cell_range = _present(group.get("range"), "Not available")
    description = group.get("summary")
    if description is None or (isinstance(description, str) and not description.strip()):
        description = f"{count:,} related occurrence(s) were consolidated into this finding."
    omitted = _as_int(group.get("omitted_count"), 0)
    omitted_html = (
        '<p class="omitted-note">'
        f'<strong>{omitted:,}</strong> additional occurrence(s) are represented by this group but not repeated here.'
        "</p>"
        if omitted
        else ""
    )
    searchable_parts = [category, code, title, severity, sheet, cell_range, description]
    for sample in _items(group.get("samples")):
        if isinstance(sample, Mapping):
            searchable_parts.extend(sample.values())
    search_blob = " ".join(_display(part) for part in searchable_parts).casefold()
    count_label = "change" if kind == "valid" else "occurrence"
    if count != 1:
        count_label += "s"

    return f"""
<details class="finding-card finding-{_attr(severity_tone)}"
         data-finding-card
         data-kind="{_attr(kind)}"
         data-severity="{_attr(severity)}"
         data-category="{_attr(category)}"
         data-search="{_attr(search_blob)}">
  <summary>
    <span class="finding-summary-copy">
      <span class="finding-kicker">{_text(category)} <span aria-hidden="true">\u00b7</span> {_text(code)}</span>
      <strong>{_text(title)}</strong>
      <span class="finding-location">{_text(sheet)} <span aria-hidden="true">/</span> {_text(cell_range)}</span>
    </span>
    <span class="finding-summary-meta">
      <span class="severity-badge severity-{_attr(severity_tone)}">{_text(severity.upper())}</span>
      <span class="count-badge">{count:,} {count_label}</span>
      <span class="disclosure-icon" aria-hidden="true"></span>
    </span>
  </summary>
  <div class="finding-body">
    <p class="finding-description">{_text(description)}</p>
    <dl class="finding-facts">
      <div><dt>Sheet</dt><dd>{_text(sheet)}</dd></div>
      <div><dt>Range</dt><dd>{_text(cell_range)}</dd></div>
      <div><dt>Grouped count</dt><dd>{count:,}</dd></div>
    </dl>
    {_sample_rows(group)}
    {omitted_html}
  </div>
</details>"""


def _render_group_section(
    groups: Sequence[Mapping[str, Any]],
    *,
    section_id: str,
    kind: str,
    title: str,
    description: str,
) -> str:
    group_html = "".join(_render_group(group, kind) for group in groups)
    if groups:
        body = group_html + '<p class="filtered-empty" hidden>No groups match the current filters.</p>'
    else:
        body = '<div class="empty-state"><strong>Nothing to show</strong><span>No groups were recorded in this section.</span></div>'
    total = _total_count(groups)
    return f"""
<section class="report-section finding-section" id="{_attr(section_id)}" data-finding-section>
  <div class="section-heading">
    <div><p class="section-eyebrow">{len(groups):,} grouped item{'' if len(groups) == 1 else 's'} \u00b7 {total:,} occurrence{'' if total == 1 else 's'}</p>
      <h2>{_text(title)}</h2><p>{_text(description)}</p></div>
  </div>
  <div class="finding-list">{body}</div>
</section>"""


def _render_coverage_notes(notes: Any) -> str:
    if isinstance(notes, Mapping):
        rows = "".join(
            f'<div><dt>{_text(_humanize(key))}</dt><dd>{_text(value)}</dd></div>'
            for key, value in notes.items()
        )
        return f'<dl class="coverage-list">{rows}</dl>' if rows else _empty_coverage()
    values = _items(notes)
    if not values:
        return _empty_coverage()
    return '<ul class="coverage-bullets">' + "".join(f"<li>{_text(note)}</li>" for note in values) + "</ul>"


def _empty_coverage() -> str:
    return '<p class="empty-inline">No coverage notes were provided for this run.</p>'


_BASE_CSS = r"""
:root {
  color-scheme: light;
  --ink: #132238;
  --muted: #607087;
  --subtle: #8996a8;
  --line: #dbe3ec;
  --line-strong: #c7d2df;
  --surface: #ffffff;
  --surface-soft: #f5f8fb;
  --canvas: #edf3f8;
  --navy: #0b2948;
  --blue: #1769aa;
  --blue-soft: #e7f2fb;
  --green: #16734a;
  --green-soft: #e7f6ef;
  --amber: #9a6100;
  --amber-soft: #fff3d7;
  --red: #b4232c;
  --red-soft: #fdebed;
  --violet: #6845a5;
  --violet-soft: #f0eafd;
  --shadow: 0 14px 34px rgba(24, 48, 77, .09);
  --radius: 16px;
  --radius-sm: 10px;
  font-family: Inter, Aptos, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
  font-synthesis: none;
}
* { box-sizing: border-box; }
html { scroll-behavior: smooth; }
body {
  margin: 0;
  color: var(--ink);
  background:
    radial-gradient(circle at 8% -10%, rgba(77, 157, 214, .16), transparent 30rem),
    radial-gradient(circle at 95% 3%, rgba(61, 126, 104, .10), transparent 25rem),
    var(--canvas);
  line-height: 1.5;
}
a { color: var(--blue); text-underline-offset: .18em; }
a:hover { color: #0c4e84; }
button, input, select { font: inherit; }
button:focus-visible, input:focus-visible, select:focus-visible, a:focus-visible, summary:focus-visible {
  outline: 3px solid rgba(23, 105, 170, .32);
  outline-offset: 2px;
}
.skip-link {
  position: fixed; z-index: 100; left: 1rem; top: .5rem; padding: .65rem 1rem;
  color: white; background: var(--navy); border-radius: .5rem; transform: translateY(-150%);
}
.skip-link:focus { transform: translateY(0); }
.site-header {
  color: white;
  background: linear-gradient(122deg, #071d34 0%, #0b3559 60%, #105b79 100%);
  border-bottom: 1px solid rgba(255,255,255,.12);
}
.header-inner, .page-shell { width: min(1460px, calc(100% - 3rem)); margin-inline: auto; }
.header-inner { padding: 2rem 0 4.5rem; }
.topline { display: flex; justify-content: space-between; align-items: center; gap: 1rem; }
.brand { display: inline-flex; align-items: center; gap: .7rem; color: white; text-decoration: none; font-weight: 720; letter-spacing: .01em; }
.brand-mark {
  display: grid; place-items: center; width: 2rem; height: 2rem; border: 1px solid rgba(255,255,255,.3);
  border-radius: .55rem; background: rgba(255,255,255,.1); font-size: .76rem; letter-spacing: .08em;
}
.back-link { color: #dceefe; font-size: .9rem; font-weight: 650; text-decoration: none; }
.back-link:hover { color: white; text-decoration: underline; }
.hero { margin-top: 2.5rem; display: grid; grid-template-columns: minmax(0, 1fr) auto; gap: 2rem; align-items: end; }
.hero-kicker, .section-eyebrow {
  margin: 0 0 .45rem; color: #70c2ec; font-size: .76rem; line-height: 1.2; font-weight: 780;
  letter-spacing: .1em; text-transform: uppercase;
}
.hero h1 { max-width: 930px; margin: 0; font-size: clamp(2rem, 5vw, 3.5rem); line-height: 1.04; letter-spacing: -.04em; }
.hero-description { max-width: 760px; margin: .9rem 0 0; color: #c7dced; font-size: 1rem; }
.hero-status { align-self: center; }
.status-badge {
  display: inline-flex; align-items: center; gap: .45rem; min-height: 1.8rem; padding: .32rem .68rem;
  border: 1px solid transparent; border-radius: 999px; font-size: .74rem; font-weight: 800; letter-spacing: .035em;
}
.hero-status .status-badge { padding: .55rem .85rem; box-shadow: 0 4px 16px rgba(0,0,0,.12); }
.status-dot { width: .46rem; height: .46rem; border-radius: 50%; background: currentColor; box-shadow: 0 0 0 3px rgba(255,255,255,.25); }
.status-pass { color: #0f6640; background: var(--green-soft); border-color: #b9e5ce; }
.status-fail { color: #a51620; background: var(--red-soft); border-color: #f2c0c5; }
.status-warn { color: #825000; background: var(--amber-soft); border-color: #efd69a; }
.status-neutral { color: #4f6074; background: #edf1f5; border-color: #d6dee7; }
.page-shell { position: relative; margin-top: -2.5rem; padding-bottom: 4rem; }
.metric-grid { display: grid; grid-template-columns: repeat(6, minmax(0, 1fr)); gap: .85rem; margin-bottom: 1.2rem; }
.metric-card {
  min-width: 0; padding: 1.05rem 1.15rem; background: var(--surface); border: 1px solid var(--line);
  border-radius: var(--radius-sm); box-shadow: 0 8px 20px rgba(26, 50, 80, .06); border-top: 3px solid var(--line-strong);
}
.metric-pass { border-top-color: #36a56f; }
.metric-fail { border-top-color: #d44a53; }
.metric-warn { border-top-color: #d69a28; }
.metric-info { border-top-color: #4b91c5; }
.metric-label { display: block; color: var(--muted); font-size: .72rem; font-weight: 760; letter-spacing: .055em; text-transform: uppercase; }
.metric-value { display: block; margin-top: .28rem; overflow-wrap: anywhere; font-size: clamp(1.28rem, 2.2vw, 1.75rem); line-height: 1.2; }
.metric-note { display: block; margin-top: .25rem; color: var(--subtle); font-size: .74rem; }
.report-section {
  margin-top: 1.2rem; padding: 1.45rem; background: var(--surface); border: 1px solid var(--line);
  border-radius: var(--radius); box-shadow: var(--shadow);
}
.section-heading { display: flex; justify-content: space-between; align-items: end; gap: 1rem; margin-bottom: 1rem; }
.section-heading h2 { margin: 0; font-size: 1.22rem; letter-spacing: -.018em; }
.section-heading p:not(.section-eyebrow) { max-width: 850px; margin: .3rem 0 0; color: var(--muted); font-size: .91rem; }
.section-eyebrow { color: var(--blue); }
.metadata-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: .7rem; margin: 0; }
.metadata-grid > div, .coverage-list > div {
  min-width: 0; padding: .78rem .9rem; background: var(--surface-soft); border: 1px solid #e4eaf1; border-radius: .65rem;
}
.metadata-grid dt, .coverage-list dt { color: var(--muted); font-size: .69rem; font-weight: 780; letter-spacing: .055em; text-transform: uppercase; }
.metadata-grid dd, .coverage-list dd { margin: .2rem 0 0; overflow-wrap: anywhere; font-weight: 650; }
.hash { font-family: "Cascadia Mono", Consolas, monospace; font-size: .77rem; font-weight: 500 !important; }
.summary-grid { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 0; margin: 0; border: 1px solid var(--line); border-radius: .75rem; overflow: hidden; }
.summary-item { min-width: 0; padding: .8rem .95rem; border-right: 1px solid var(--line); border-bottom: 1px solid var(--line); }
.summary-item:nth-child(4n) { border-right: 0; }
.summary-item:nth-last-child(-n+4) { border-bottom: 0; }
.summary-item dt { color: var(--muted); font-size: .7rem; font-weight: 760; text-transform: uppercase; letter-spacing: .045em; }
.summary-item dd { margin: .16rem 0 0; overflow-wrap: anywhere; font-size: 1.08rem; font-weight: 760; }
.summary-overflow { margin: .7rem 0 0; color: var(--muted); font-size: .82rem; }
.coverage-list { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: .65rem; margin: 0; }
.coverage-bullets { margin: 0; padding-left: 1.2rem; color: var(--muted); }
.coverage-bullets li + li { margin-top: .42rem; }
.scope-note { margin: 1rem 0 0; padding: .75rem .9rem; color: #4b5d70; background: #edf5fb; border-left: 3px solid #4b91c5; border-radius: .25rem .55rem .55rem .25rem; font-size: .82rem; }
.control-bar {
  position: sticky; z-index: 20; top: .6rem; display: grid; grid-template-columns: minmax(220px, 1.6fr) repeat(3, minmax(130px, .6fr)) auto;
  gap: .7rem; align-items: end; margin-top: 1.2rem; padding: .85rem; background: rgba(255,255,255,.94);
  border: 1px solid var(--line); border-radius: .9rem; box-shadow: 0 10px 30px rgba(27, 53, 82, .12); backdrop-filter: blur(10px);
}
.control { min-width: 0; }
.control label { display: block; margin: 0 0 .28rem .1rem; color: var(--muted); font-size: .68rem; font-weight: 780; text-transform: uppercase; letter-spacing: .05em; }
.control input, .control select {
  width: 100%; min-height: 2.5rem; padding: .55rem .7rem; color: var(--ink); background: white;
  border: 1px solid var(--line-strong); border-radius: .55rem;
}
.control input::placeholder { color: #8c99aa; }
.button-cluster { display: flex; gap: .45rem; align-items: center; }
.action-button {
  min-height: 2.5rem; padding: .52rem .75rem; color: #28435e; background: #f2f6f9; border: 1px solid var(--line-strong);
  border-radius: .55rem; cursor: pointer; white-space: nowrap; font-size: .8rem; font-weight: 700;
}
.action-button:hover { background: #e7eff5; }
.results-count { margin: .65rem .25rem 0; color: var(--muted); font-size: .82rem; }
.finding-list { display: grid; gap: .65rem; }
.finding-card { overflow: hidden; border: 1px solid var(--line); border-left: 4px solid var(--line-strong); border-radius: .75rem; background: white; }
.finding-card.finding-fail { border-left-color: #ce4049; }
.finding-card.finding-warn { border-left-color: #d49522; }
.finding-card.finding-low { border-left-color: #6d8aa3; }
.finding-card.finding-info { border-left-color: #438aba; }
.finding-card summary { display: flex; justify-content: space-between; gap: 1rem; align-items: center; padding: .9rem 1rem; cursor: pointer; list-style: none; }
.finding-card summary::-webkit-details-marker { display: none; }
.finding-card summary:hover { background: #f8fafc; }
.finding-summary-copy { display: grid; min-width: 0; gap: .15rem; }
.finding-kicker { color: var(--blue); font-size: .66rem; font-weight: 800; letter-spacing: .055em; text-transform: uppercase; }
.finding-summary-copy strong { overflow-wrap: anywhere; font-size: .98rem; }
.finding-location { color: var(--muted); font-size: .77rem; overflow-wrap: anywhere; }
.finding-summary-meta { display: flex; flex: 0 0 auto; align-items: center; gap: .45rem; }
.severity-badge, .count-badge { padding: .25rem .5rem; border-radius: 999px; font-size: .66rem; line-height: 1.2; font-weight: 820; letter-spacing: .035em; }
.severity-fail { color: var(--red); background: var(--red-soft); }
.severity-warn { color: var(--amber); background: var(--amber-soft); }
.severity-low { color: #526d84; background: #eaf0f4; }
.severity-info { color: var(--blue); background: var(--blue-soft); }
.count-badge { color: #4f6074; background: #edf1f5; white-space: nowrap; }
.disclosure-icon { width: .55rem; height: .55rem; border-right: 2px solid #718196; border-bottom: 2px solid #718196; transform: rotate(45deg) translate(-2px, 2px); transition: transform .18s ease; }
.finding-card[open] .disclosure-icon { transform: rotate(225deg) translate(-1px, -1px); }
.finding-body { padding: 0 1rem 1rem; border-top: 1px solid var(--line); background: #fbfcfe; }
.finding-description { margin: .9rem 0; }
.finding-facts { display: flex; flex-wrap: wrap; gap: .55rem; margin: 0 0 .9rem; }
.finding-facts > div { min-width: 120px; padding: .48rem .65rem; background: white; border: 1px solid var(--line); border-radius: .45rem; }
.finding-facts dt { color: var(--muted); font-size: .64rem; font-weight: 780; text-transform: uppercase; letter-spacing: .045em; }
.finding-facts dd { margin: .08rem 0 0; overflow-wrap: anywhere; font-size: .8rem; font-weight: 650; }
.sample-table-wrap, .country-table-wrap { overflow-x: auto; border: 1px solid var(--line); border-radius: .6rem; background: white; }
table { width: 100%; border-collapse: collapse; }
caption { position: absolute; width: 1px; height: 1px; overflow: hidden; clip: rect(0 0 0 0); white-space: nowrap; }
th { color: #52657a; background: #eef3f7; font-size: .68rem; letter-spacing: .04em; text-align: left; text-transform: uppercase; }
th, td { padding: .55rem .65rem; border-bottom: 1px solid var(--line); vertical-align: top; }
tbody tr:last-child td { border-bottom: 0; }
td { max-width: 320px; overflow-wrap: anywhere; font-size: .76rem; }
.value-cell { font-family: "Cascadia Mono", Consolas, monospace; font-size: .71rem; }
.omitted-note { margin: .8rem 0 0; color: var(--muted); font-size: .78rem; }
.empty-state { display: grid; justify-items: center; gap: .2rem; padding: 2.2rem 1rem; color: var(--muted); border: 1px dashed var(--line-strong); border-radius: .75rem; text-align: center; }
.empty-state strong { color: var(--ink); }
.empty-inline, .filtered-empty { margin: 0; padding: .85rem; color: var(--muted); background: var(--surface-soft); border-radius: .6rem; }
.page-footer { padding: 1.4rem 0 2rem; color: #6d7b8d; font-size: .75rem; text-align: center; }
[hidden] { display: none !important; }
noscript { display: block; margin: 1rem 0; padding: .8rem; color: var(--amber); background: var(--amber-soft); border-radius: .6rem; }
@media (max-width: 1120px) {
  .metric-grid { grid-template-columns: repeat(3, minmax(0, 1fr)); }
  .control-bar { grid-template-columns: repeat(3, minmax(0, 1fr)); }
  .control-search { grid-column: span 2; }
}
@media (max-width: 720px) {
  .header-inner, .page-shell { width: min(100% - 1.25rem, 1460px); }
  .header-inner { padding-top: 1.15rem; }
  .hero { grid-template-columns: 1fr; gap: 1rem; margin-top: 2rem; }
  .hero-status { justify-self: start; }
  .metric-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
  .report-section { padding: 1rem; }
  .metadata-grid, .coverage-list, .summary-grid { grid-template-columns: 1fr; }
  .summary-item, .summary-item:nth-child(4n), .summary-item:nth-last-child(-n+4) { border-right: 0; border-bottom: 1px solid var(--line); }
  .summary-item:last-child { border-bottom: 0; }
  .control-bar { position: static; grid-template-columns: 1fr 1fr; }
  .control-search { grid-column: 1 / -1; }
  .button-cluster { grid-column: 1 / -1; }
  .finding-card summary { align-items: flex-start; }
  .finding-summary-meta { flex-wrap: wrap; justify-content: flex-end; }
  .finding-location { max-width: 55vw; }
}
@media (max-width: 460px) {
  .topline { align-items: flex-start; }
  .metric-grid, .control-bar { grid-template-columns: 1fr; }
  .control-search, .button-cluster { grid-column: auto; }
  .finding-card summary { display: grid; }
  .finding-summary-meta { justify-content: flex-start; }
  .finding-location { max-width: none; }
}
@media (prefers-reduced-motion: reduce) {
  html { scroll-behavior: auto; }
  *, *::before, *::after { transition-duration: .01ms !important; animation-duration: .01ms !important; }
}
@media print {
  body { background: white; }
  .site-header { color: var(--ink); background: white; }
  .hero-description, .hero-kicker { color: var(--muted); }
  .control-bar, .back-link, .page-footer { display: none !important; }
  .page-shell { width: 100%; margin-top: 0; }
  .metric-card, .report-section { box-shadow: none; break-inside: avoid; }
}
"""


_COUNTRY_JS = r"""
(() => {
  'use strict';
  const cards = Array.from(document.querySelectorAll('[data-finding-card]'));
  const search = document.getElementById('finding-search');
  const severity = document.getElementById('severity-filter');
  const category = document.getElementById('category-filter');
  const kind = document.getElementById('kind-filter');
  const result = document.getElementById('filter-results');

  function normalize(value) {
    return String(value || '').trim().toLocaleLowerCase();
  }

  function applyFilters() {
    const query = normalize(search.value);
    const severityValue = normalize(severity.value);
    const categoryValue = normalize(category.value);
    const kindValue = normalize(kind.value);
    let shown = 0;
    cards.forEach((card) => {
      const matches = (!query || normalize(card.dataset.search).includes(query)) &&
        (!severityValue || normalize(card.dataset.severity) === severityValue) &&
        (!categoryValue || normalize(card.dataset.category) === categoryValue) &&
        (!kindValue || normalize(card.dataset.kind) === kindValue);
      card.hidden = !matches;
      if (matches) shown += 1;
    });
    document.querySelectorAll('[data-finding-section]').forEach((section) => {
      const sectionCards = Array.from(section.querySelectorAll('[data-finding-card]'));
      const empty = section.querySelector('.filtered-empty');
      if (empty) empty.hidden = !sectionCards.length || sectionCards.some((card) => !card.hidden);
    });
    result.textContent = `${shown.toLocaleString()} of ${cards.length.toLocaleString()} groups shown`;
  }

  [search, severity, category, kind].forEach((control) => {
    control.addEventListener(control === search ? 'input' : 'change', applyFilters);
  });
  document.getElementById('clear-filters').addEventListener('click', () => {
    search.value = '';
    severity.value = '';
    category.value = '';
    kind.value = '';
    applyFilters();
    search.focus();
  });
  document.getElementById('expand-visible').addEventListener('click', () => {
    cards.forEach((card) => { if (!card.hidden) card.open = true; });
  });
  document.getElementById('collapse-all').addEventListener('click', () => {
    cards.forEach((card) => { card.open = false; });
  });
  applyFilters();
})();
"""


def write_country_report(
    report: dict,
    output_path: Path,
    global_filename: str = "index.html",
) -> None:
    """Write one country's detailed, offline integrity report."""

    output_path = Path(output_path)
    primary_groups = _groups(report.get("groups"))
    invalid_groups = _groups(report.get("invalid_input_groups"))
    valid_groups = _groups(report.get("valid_change_groups"))
    symptom_groups = _groups(report.get("symptom_groups"))
    all_groups = primary_groups + invalid_groups + symptom_groups + valid_groups

    country = _present(report.get("country"), "Unknown country")
    overall_status = _normal_status(report.get("status"))
    integrity_status = _normal_status(report.get("integrity_status"))
    input_status = _normal_status(report.get("input_status"))
    primary_count = _total_count(primary_groups)
    invalid_count = _total_count(invalid_groups)
    symptom_count = _total_count(symptom_groups)
    valid_count = _total_count(valid_groups)

    severities = sorted(
        {_severity(group.get("severity")) for group in all_groups},
        key=lambda value: (_SEVERITY_ORDER.get(value, 99), value),
    )
    categories = sorted(
        {_present(group.get("category"), "Uncategorized") for group in all_groups},
        key=str.casefold,
    )
    severity_options = "".join(
        f'<option value="{_attr(value)}">{_text(value.title())}</option>' for value in severities
    )
    category_options = "".join(
        f'<option value="{_attr(value)}">{_text(value)}</option>' for value in categories
    )

    metric_cards = "".join(
        (
            _metric_card("Overall", overall_status, "Submission assessment", _status_tone(overall_status)),
            _metric_card("Integrity", integrity_status, "Protected workbook content", _status_tone(integrity_status)),
            _metric_card("KPI input", input_status, f"{invalid_count:,} invalid occurrence(s)", _status_tone(input_status)),
            _metric_card("Protected deviations", f"{primary_count:,}", f"{len(primary_groups):,} grouped findings", "fail" if primary_count else "pass"),
            _metric_card("Impact indicators", f"{symptom_count:,}", f"{len(symptom_groups):,} grouped symptoms", "warn" if symptom_count else "pass"),
            _metric_card("Valid changes", f"{valid_count:,}", f"{len(valid_groups):,} grouped input changes", "info"),
        )
    )

    metadata = (
        ("Detected KPI sheet", _present(report.get("kpi_sheet"))),
        ("KPI header row", _present(report.get("kpi_header_row"))),
        ("Original workbook", _present(report.get("original_file"), "Not provided")),
        ("Returned workbook", _present(report.get("returned_file"), "Not provided")),
        ("Original SHA-256", _present(report.get("original_sha256"), "Not available")),
        ("Returned SHA-256", _present(report.get("returned_sha256"), "Not available")),
    )
    metadata_html = "".join(
        f'<div><dt>{_text(label)}</dt><dd class="{"hash" if "SHA" in label else ""}">{_text(value)}</dd></div>'
        for label, value in metadata
    )

    html_document = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="color-scheme" content="light">
  <title>{_text(country)} \u00b7 POPS integrity report</title>
  <style>{_BASE_CSS}</style>
</head>
<body>
  <a class="skip-link" href="#main-content">Skip to report</a>
  <header class="site-header">
    <div class="header-inner">
      <div class="topline">
        <a class="brand" href="{_attr(_local_href(global_filename))}"><span class="brand-mark">PI</span><span>POPS Integrity</span></a>
        <a class="back-link" href="{_attr(_local_href(global_filename))}">\u2190 Global overview</a>
      </div>
      <div class="hero">
        <div><p class="hero-kicker">Country assessment</p><h1>{_text(country)}</h1>
          <p class="hero-description">A grouped comparison of the returned workbook against its original, with KPI input changes kept distinct from protected-content deviations.</p></div>
        <div class="hero-status" aria-label="Overall status">{_status_badge(overall_status)}</div>
      </div>
    </div>
  </header>
  <main class="page-shell" id="main-content">
    <section class="metric-grid" aria-label="Headline results">{metric_cards}</section>

    <section class="report-section" id="workbook-context">
      <div class="section-heading"><div><p class="section-eyebrow">Detection context</p><h2>Workbooks and KPI table</h2>
        <p>The detected KPI sheet and header anchor the authorized-input comparison; hashes identify the exact files used.</p></div></div>
      <dl class="metadata-grid">{metadata_html}</dl>
    </section>

    <section class="report-section" id="summary-counts">
      <div class="section-heading"><div><p class="section-eyebrow">Run summary</p><h2>Summary counts</h2>
        <p>Compact metrics emitted by the checker. Detailed occurrences remain consolidated below.</p></div></div>
      {_render_summary_counts(report.get("summary"))}
    </section>

    <section class="report-section" id="coverage">
      <div class="section-heading"><div><p class="section-eyebrow">Interpretation</p><h2>Coverage notes</h2>
        <p>Scope, limitations, and observations that affect how this result should be read.</p></div></div>
      {_render_coverage_notes(report.get("coverage_notes"))}
      <p class="scope-note"><strong>Scope reminder:</strong> a clean status means no deviations were found within the checks performed; it does not make claims about unsupported workbook features.</p>
    </section>

    <section aria-label="Finding filters">
      <div class="control-bar">
        <div class="control control-search"><label for="finding-search">Search groups</label><input id="finding-search" type="search" placeholder="KPI, cell, sheet, code, period\u2026" autocomplete="off"></div>
        <div class="control"><label for="kind-filter">Section</label><select id="kind-filter"><option value="">All sections</option><option value="primary">Template deviations</option><option value="invalid">Invalid KPI input</option><option value="symptom">Impact indicators</option><option value="valid">Valid changes</option></select></div>
        <div class="control"><label for="severity-filter">Severity</label><select id="severity-filter"><option value="">All severities</option>{severity_options}</select></div>
        <div class="control"><label for="category-filter">Category</label><select id="category-filter"><option value="">All categories</option>{category_options}</select></div>
        <div class="button-cluster"><button class="action-button" id="clear-filters" type="button">Clear</button><button class="action-button" id="expand-visible" type="button">Expand</button><button class="action-button" id="collapse-all" type="button">Collapse</button></div>
      </div>
      <p class="results-count" id="filter-results" role="status" aria-live="polite">{len(all_groups):,} groups shown</p>
      <noscript>Filtering and expand/collapse shortcuts require JavaScript. Every finding remains available in the sections below.</noscript>
    </section>

    {_render_group_section(primary_groups, section_id="template-deviations", kind="primary", title="Template integrity deviations", description="Workbook structure, protected content, and dependency changes. Related cells are consolidated by type and location.")}
    {_render_group_section(invalid_groups, section_id="invalid-inputs", kind="invalid", title="Invalid KPI input", description="Changes made at editable KPI coordinates that are not accepted as country-supplied values, such as formulas or Excel errors.")}
    {_render_group_section(symptom_groups, section_id="impact-indicators", kind="symptom", title="Impact indicators", description="Downstream or consequential observations retained as evidence without duplicating their likely primary finding.")}
    {_render_group_section(valid_groups, section_id="valid-input-changes", kind="valid", title="Valid KPI input changes", description="Authorized value changes whose original cells contained an accepted blank, dash, zero, or zero-percent placeholder.")}
  </main>
  <footer class="page-footer">POPS Integrity \u00b7 Offline report \u00b7 All workbook values are rendered as text</footer>
  <script>{_COUNTRY_JS}</script>
</body>
</html>
"""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(html_document, encoding="utf-8")


_GLOBAL_CSS = r"""
.distribution-grid { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: .8rem; }
.distribution-card { padding: .9rem; border: 1px solid var(--line); border-radius: .7rem; background: var(--surface-soft); }
.distribution-card h3 { margin: 0 0 .65rem; font-size: .88rem; }
.distribution-list { display: grid; gap: .45rem; margin: 0; }
.distribution-row { display: grid; grid-template-columns: minmax(90px, auto) 1fr auto; gap: .6rem; align-items: center; }
.distribution-row dt, .distribution-row dd { margin: 0; font-size: .76rem; }
.distribution-row dt { overflow-wrap: anywhere; font-weight: 680; }
.distribution-row dd { color: var(--muted); font-variant-numeric: tabular-nums; }
.distribution-track { height: .42rem; overflow: hidden; background: #dfe7ee; border-radius: 999px; }
.distribution-fill { display: block; height: 100%; min-width: 2px; border-radius: inherit; background: #7894aa; }
.distribution-fill.status-pass { background: #2c9461; }
.distribution-fill.status-fail { background: #cb3f48; }
.distribution-fill.status-warn { background: #cf8b18; }
.global-controls { grid-template-columns: minmax(240px, 1.7fr) repeat(3, minmax(130px, .7fr)) auto; }
.sort-button { display: inline-flex; align-items: center; gap: .35rem; padding: 0; color: inherit; background: transparent; border: 0; cursor: pointer; font: inherit; font-weight: inherit; letter-spacing: inherit; text-transform: inherit; }
.sort-indicator::after { content: "↕"; color: #8a98a8; font-size: .8rem; }
th[aria-sort="ascending"] .sort-indicator::after { content: "↑"; color: var(--blue); }
th[aria-sort="descending"] .sort-indicator::after { content: "↓"; color: var(--blue); }
.country-table { min-width: 980px; }
.country-table th { position: sticky; top: 0; z-index: 1; }
.country-table tbody tr:hover { background: #f7fafc; }
.country-table td { vertical-align: middle; font-size: .79rem; }
.country-link { display: inline-block; color: var(--ink); font-weight: 760; text-decoration: none; }
.country-link:hover { color: var(--blue); text-decoration: underline; }
.country-subline { display: block; max-width: 230px; margin-top: .15rem; color: var(--muted); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-size: .68rem; }
.numeric { text-align: right; font-variant-numeric: tabular-nums; }
.report-link { display: inline-flex; align-items: center; gap: .3rem; font-weight: 700; text-decoration: none; white-space: nowrap; }
.report-link::after { content: "→"; }
.missing-report { color: var(--subtle); font-size: .72rem; }
@media (max-width: 1120px) {
  .global-controls { grid-template-columns: repeat(3, minmax(0, 1fr)); }
}
@media (max-width: 720px) {
  .distribution-grid { grid-template-columns: 1fr; }
  .global-controls { grid-template-columns: 1fr 1fr; }
  .global-controls .control-search { grid-column: 1 / -1; }
}
@media (max-width: 460px) {
  .global-controls { grid-template-columns: 1fr; }
  .global-controls .control-search { grid-column: auto; }
}
"""


_GLOBAL_JS = r"""
(() => {
  'use strict';
  const tbody = document.getElementById('country-rows');
  const rows = tbody ? Array.from(tbody.querySelectorAll('[data-country-row]')) : [];
  const search = document.getElementById('country-search');
  const overall = document.getElementById('overall-filter');
  const integrity = document.getElementById('integrity-filter');
  const input = document.getElementById('input-filter');
  const result = document.getElementById('country-results');

  function normalize(value) {
    return String(value || '').trim().toLocaleLowerCase();
  }

  function applyFilters() {
    const query = normalize(search.value);
    const overallValue = normalize(overall.value);
    const integrityValue = normalize(integrity.value);
    const inputValue = normalize(input.value);
    let shown = 0;
    rows.forEach((row) => {
      const matches = (!query || normalize(row.dataset.search).includes(query)) &&
        (!overallValue || normalize(row.dataset.overall) === overallValue) &&
        (!integrityValue || normalize(row.dataset.integrity) === integrityValue) &&
        (!inputValue || normalize(row.dataset.input) === inputValue);
      row.hidden = !matches;
      if (matches) shown += 1;
    });
    result.textContent = `${shown.toLocaleString()} of ${rows.length.toLocaleString()} countries shown`;
    const empty = document.getElementById('no-country-match');
    if (empty) empty.hidden = shown !== 0;
  }

  [search, overall, integrity, input].forEach((control) => {
    control.addEventListener(control === search ? 'input' : 'change', applyFilters);
  });
  document.getElementById('clear-country-filters').addEventListener('click', () => {
    search.value = '';
    overall.value = '';
    integrity.value = '';
    input.value = '';
    applyFilters();
    search.focus();
  });

  document.querySelectorAll('[data-sort]').forEach((button) => {
    button.addEventListener('click', () => {
      const header = button.closest('th');
      const key = button.dataset.sort;
      const type = button.dataset.type || 'text';
      const wasAscending = header.getAttribute('aria-sort') === 'ascending';
      const direction = wasAscending ? -1 : 1;
      document.querySelectorAll('th[aria-sort]').forEach((cell) => cell.setAttribute('aria-sort', 'none'));
      header.setAttribute('aria-sort', direction === 1 ? 'ascending' : 'descending');
      rows.sort((left, right) => {
        let a = left.dataset[key] || '';
        let b = right.dataset[key] || '';
        if (type === 'number') {
          a = Number(a) || 0;
          b = Number(b) || 0;
          return (a - b) * direction;
        }
        return a.localeCompare(b, undefined, {numeric: true, sensitivity: 'base'}) * direction;
      });
      rows.forEach((row) => tbody.appendChild(row));
    });
  });
  applyFilters();
})();
"""


def _distribution_card(title: str, statuses: Sequence[str]) -> str:
    counts = Counter(statuses)
    total = len(statuses)
    if not counts:
        return f'<article class="distribution-card"><h3>{_text(title)}</h3><p class="empty-inline">No data</p></article>'
    rows: list[str] = []
    for status, count in sorted(
        counts.items(), key=lambda item: (_STATUS_ORDER.get(item[0], 99), item[0])
    ):
        percentage = (count / total * 100) if total else 0
        rows.append(
            '<div class="distribution-row">'
            f'<dt>{_text(status)}</dt><span class="distribution-track" aria-hidden="true">'
            f'<span class="distribution-fill status-{_attr(_status_tone(status))}" style="width:{percentage:.2f}%"></span></span>'
            f'<dd>{count:,}</dd></div>'
        )
    return (
        f'<article class="distribution-card"><h3>{_text(title)}</h3>'
        f'<dl class="distribution-list">{"".join(rows)}</dl></article>'
    )


def _status_options(values: Sequence[str]) -> str:
    unique = sorted(set(values), key=lambda value: (_STATUS_ORDER.get(value, 99), value))
    return "".join(f'<option value="{_attr(value)}">{_text(value)}</option>' for value in unique)


def _global_row(report: Mapping[str, Any]) -> str:
    country = _present(report.get("country"), "Unknown country")
    overall = _normal_status(report.get("status"))
    integrity = _normal_status(report.get("integrity_status"))
    input_status = _normal_status(report.get("input_status"))
    primary = _groups(report.get("groups"))
    symptoms = _groups(report.get("symptom_groups"))
    valid = _groups(report.get("valid_change_groups"))
    primary_count = _total_count(primary)
    symptom_count = _total_count(symptoms)
    valid_count = _total_count(valid)
    kpi_sheet = _present(report.get("kpi_sheet"))
    original = _present(report.get("original_file"), "Original not provided")
    returned = _present(report.get("returned_file"), "Return not provided")
    report_file = report.get("report_file")
    if report_file:
        country_html = f'<a class="country-link" href="{_attr(_local_href(report_file))}">{_text(country)}</a>'
        report_link = f'<a class="report-link" href="{_attr(_local_href(report_file))}">Open</a>'
    else:
        country_html = f'<span class="country-link">{_text(country)}</span>'
        report_link = '<span class="missing-report">Unavailable</span>'
    search_blob = " ".join((country, overall, integrity, input_status, kpi_sheet, original, returned)).casefold()
    return f"""
<tr data-country-row
    data-search="{_attr(search_blob)}"
    data-overall="{_attr(overall)}"
    data-integrity="{_attr(integrity)}"
    data-input="{_attr(input_status)}"
    data-country="{_attr(country.casefold())}"
    data-findings="{primary_count}"
    data-symptoms="{symptom_count}"
    data-valid="{valid_count}">
  <td>{country_html}<span class="country-subline" title="{_attr(returned)}">{_text(returned)}</span></td>
  <td>{_status_badge(overall)}</td>
  <td>{_status_badge(integrity)}</td>
  <td>{_status_badge(input_status)}</td>
  <td>{_text(kpi_sheet)}</td>
  <td class="numeric">{primary_count:,}</td>
  <td class="numeric">{symptom_count:,}</td>
  <td class="numeric">{valid_count:,}</td>
  <td>{report_link}</td>
</tr>"""


def write_global_report(reports: list[dict], output_path: Path) -> None:
    """Write the cross-country, offline POPS integrity overview."""

    output_path = Path(output_path)
    normalized_reports = [dict(report) for report in reports if isinstance(report, Mapping)]
    normalized_reports.sort(key=lambda report: _present(report.get("country"), "Unknown country").casefold())

    overall_statuses = [_normal_status(report.get("status")) for report in normalized_reports]
    integrity_statuses = [_normal_status(report.get("integrity_status")) for report in normalized_reports]
    input_statuses = [_normal_status(report.get("input_status")) for report in normalized_reports]
    primary_total = sum(_total_count(_groups(report.get("groups"))) for report in normalized_reports)
    symptom_total = sum(_total_count(_groups(report.get("symptom_groups"))) for report in normalized_reports)
    valid_total = sum(_total_count(_groups(report.get("valid_change_groups"))) for report in normalized_reports)
    pass_count = sum(status in {"PASS", "VALID", "COMPLETE", "OK", "CLEAN"} for status in overall_statuses)
    fail_count = sum(status in {"FAIL", "FAILED", "INVALID", "CRITICAL", "ERROR"} for status in overall_statuses)
    review_count = len(normalized_reports) - pass_count - fail_count

    metric_cards = "".join(
        (
            _metric_card("Countries", f"{len(normalized_reports):,}", "Reports in this run", "info"),
            _metric_card("Pass", f"{pass_count:,}", "Overall status", "pass"),
            _metric_card("Fail", f"{fail_count:,}", "Overall status", "fail" if fail_count else "pass"),
            _metric_card("Needs review", f"{review_count:,}", "Indeterminate or other status", "warn" if review_count else "pass"),
            _metric_card("Protected deviations", f"{primary_total:,}", "Across all countries", "fail" if primary_total else "pass"),
            _metric_card("Valid changes", f"{valid_total:,}", f"{symptom_total:,} impact indicators", "info"),
        )
    )
    distributions = "".join(
        (
            _distribution_card("Overall status", overall_statuses),
            _distribution_card("Integrity status", integrity_statuses),
            _distribution_card("KPI input status", input_statuses),
        )
    )
    rows = "".join(_global_row(report) for report in normalized_reports)
    table_body = rows or (
        '<tr><td colspan="9"><div class="empty-state"><strong>No country reports</strong>'
        '<span>Add completed comparisons to populate the overview.</span></div></td></tr>'
    )

    html_document = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="color-scheme" content="light">
  <title>POPS integrity \u00b7 Global overview</title>
  <style>{_BASE_CSS}\n{_GLOBAL_CSS}</style>
</head>
<body>
  <a class="skip-link" href="#main-content">Skip to overview</a>
  <header class="site-header">
    <div class="header-inner">
      <div class="topline"><span class="brand"><span class="brand-mark">PI</span><span>POPS Integrity</span></span></div>
      <div class="hero">
        <div><p class="hero-kicker">Consolidated assessment</p><h1>Global overview</h1>
          <p class="hero-description">A decision-ready view across countries. Open a country to inspect grouped deviations, evidence samples, and valid KPI changes without wading through repeated cell-level noise.</p></div>
        <div class="hero-status">{_status_badge("PASS" if normalized_reports and not fail_count and not review_count else "REVIEW" if normalized_reports and not fail_count else "FAIL" if fail_count else "UNKNOWN", label=f"{len(normalized_reports):,} countries")}</div>
      </div>
    </div>
  </header>
  <main class="page-shell" id="main-content">
    <section class="metric-grid" aria-label="Global headline results">{metric_cards}</section>

    <section class="report-section" id="status-distribution">
      <div class="section-heading"><div><p class="section-eyebrow">Portfolio signal</p><h2>Status distribution</h2>
        <p>Overall, protected-integrity, and KPI-input outcomes are kept distinct so one issue does not obscure the others.</p></div></div>
      <div class="distribution-grid">{distributions}</div>
    </section>

    <section aria-label="Country filters">
      <div class="control-bar global-controls">
        <div class="control control-search"><label for="country-search">Search countries</label><input id="country-search" type="search" placeholder="Country, workbook, KPI sheet\u2026" autocomplete="off"></div>
        <div class="control"><label for="overall-filter">Overall</label><select id="overall-filter"><option value="">All statuses</option>{_status_options(overall_statuses)}</select></div>
        <div class="control"><label for="integrity-filter">Integrity</label><select id="integrity-filter"><option value="">All statuses</option>{_status_options(integrity_statuses)}</select></div>
        <div class="control"><label for="input-filter">KPI input</label><select id="input-filter"><option value="">All statuses</option>{_status_options(input_statuses)}</select></div>
        <div class="button-cluster"><button class="action-button" id="clear-country-filters" type="button">Clear filters</button></div>
      </div>
      <p class="results-count" id="country-results" role="status" aria-live="polite">{len(normalized_reports):,} countries shown</p>
      <noscript>Search, filtering, and sorting require JavaScript. The complete country table remains visible below.</noscript>
    </section>

    <section class="report-section" id="countries">
      <div class="section-heading"><div><p class="section-eyebrow">Country register</p><h2>Country reports</h2>
        <p>Select a column heading to sort. Counts show consolidated occurrences, not the number of report cards.</p></div></div>
      <div class="country-table-wrap"><table class="country-table">
        <caption>Country integrity reports</caption>
        <thead><tr>
          <th scope="col" aria-sort="ascending"><button class="sort-button" type="button" data-sort="country" data-type="text">Country <span class="sort-indicator" aria-hidden="true"></span></button></th>
          <th scope="col" aria-sort="none"><button class="sort-button" type="button" data-sort="overall" data-type="text">Overall <span class="sort-indicator" aria-hidden="true"></span></button></th>
          <th scope="col" aria-sort="none"><button class="sort-button" type="button" data-sort="integrity" data-type="text">Integrity <span class="sort-indicator" aria-hidden="true"></span></button></th>
          <th scope="col" aria-sort="none"><button class="sort-button" type="button" data-sort="input" data-type="text">KPI input <span class="sort-indicator" aria-hidden="true"></span></button></th>
          <th scope="col">KPI sheet</th>
          <th scope="col" class="numeric" aria-sort="none"><button class="sort-button" type="button" data-sort="findings" data-type="number">Deviations <span class="sort-indicator" aria-hidden="true"></span></button></th>
          <th scope="col" class="numeric" aria-sort="none"><button class="sort-button" type="button" data-sort="symptoms" data-type="number">Impact <span class="sort-indicator" aria-hidden="true"></span></button></th>
          <th scope="col" class="numeric" aria-sort="none"><button class="sort-button" type="button" data-sort="valid" data-type="number">Valid <span class="sort-indicator" aria-hidden="true"></span></button></th>
          <th scope="col">Report</th>
        </tr></thead>
        <tbody id="country-rows">{table_body}</tbody>
      </table></div>
      <p class="filtered-empty" id="no-country-match" hidden>No countries match the current filters.</p>
    </section>
  </main>
  <footer class="page-footer">POPS Integrity \u00b7 Offline consolidated report</footer>
  <script>{_GLOBAL_JS}</script>
</body>
</html>
"""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(html_document, encoding="utf-8")


__all__ = ["write_country_report", "write_global_report"]
