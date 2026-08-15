"""Deterministic, compact grouping for workbook comparison findings."""

from __future__ import annotations

from collections import Counter, defaultdict
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from datetime import date, datetime, time
import math
import re
from typing import Any


_CELL_RE = re.compile(
    r"^(?:(?:'(?:[^']|'')*'|[^!]+)!)?\$?([A-Za-z]+)\$?([1-9]\d*)$"
)
_NEARBY_ROW_GAP = 2
_NEARBY_COLUMN_GAP = 2
_SEVERITY_RANK = {
    "info": 0,
    "low": 1,
    "medium": 2,
    "high": 3,
    "critical": 4,
}
_SAMPLE_FIELDS = (
    "category",
    "code",
    "title",
    "severity",
    "sheet",
    "cell",
    "row",
    "column",
    "expected",
    "actual",
    "kpi",
    "period",
    "detail",
)


@dataclass(frozen=True)
class _Finding:
    data: dict[str, Any]
    row: int | None
    column: int | None

    @property
    def coordinate(self) -> tuple[int, int] | None:
        if self.row is None or self.column is None:
            return None
        return self.row, self.column


@dataclass
class _Cluster:
    members: list[_Finding]
    kind: str
    parts: list[list[_Finding]]


def group_findings(
    findings: Iterable[dict],
    sample_limit: int = 80,
    max_groups_per_key: int = 12,
) -> list[dict]:
    """Group findings into bounded, spatially meaningful report sections.

    The primary key is category, code, sheet, and period.  Nearby cell findings
    become spatial clusters; excess clusters are folded into one explicit
    rollup.  Input dictionaries are copied and never mutated.
    """

    sample_limit = _validated_limit("sample_limit", sample_limit, allow_zero=True)
    max_groups_per_key = _validated_limit(
        "max_groups_per_key", max_groups_per_key, allow_zero=False
    )

    buckets: dict[tuple[str, str, str | None, str | None], list[_Finding]] = (
        defaultdict(list)
    )
    for raw in findings:
        if not isinstance(raw, Mapping):
            raise TypeError("each finding must be a mapping")
        data = dict(raw)
        row, column = _coordinates(data)
        item = _Finding(data=data, row=row, column=column)
        key = (
            _group_text(data.get("category"), "uncategorized"),
            _group_text(data.get("code"), "unspecified"),
            _optional_text(data.get("sheet")),
            _optional_text(data.get("period")),
        )
        buckets[key].append(item)

    groups: list[dict[str, Any]] = []
    for key in sorted(buckets, key=_base_key_sort_key):
        clusters = _clusters_for_bucket(buckets[key])
        clusters = _roll_up_clusters(clusters, max_groups_per_key)
        groups.extend(_render_group(key, cluster, sample_limit) for cluster in clusters)

    groups.sort(key=_group_sort_key)
    for index, group in enumerate(groups, 1):
        group["group_id"] = f"group-{index:04d}"
    return groups


def _validated_limit(name: str, value: Any, *, allow_zero: bool) -> int:
    if isinstance(value, bool) or not isinstance(value, int):
        raise TypeError(f"{name} must be an integer")
    minimum = 0 if allow_zero else 1
    if value < minimum:
        comparator = "non-negative" if allow_zero else "positive"
        raise ValueError(f"{name} must be {comparator}")
    return value


def _group_text(value: Any, default: str) -> str:
    text = _optional_text(value)
    return default if text is None else text


def _optional_text(value: Any) -> str | None:
    if value is None:
        return None
    text = value if isinstance(value, str) else str(value)
    return None if not text.strip() else text


def _coordinates(data: Mapping[str, Any]) -> tuple[int | None, int | None]:
    row = _positive_int(data.get("row"))
    column = _column_number(data.get("column"))
    cell = data.get("cell")
    match = _CELL_RE.fullmatch(cell.strip()) if isinstance(cell, str) else None
    if match:
        if column is None:
            column = _letters_to_column(match.group(1))
        if row is None:
            row = int(match.group(2))
    return row, column


def _positive_int(value: Any) -> int | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value if value > 0 else None
    if isinstance(value, float):
        return int(value) if value > 0 and value.is_integer() else None
    if isinstance(value, str) and value.strip().isdigit():
        number = int(value.strip())
        return number if number > 0 else None
    return None


def _column_number(value: Any) -> int | None:
    number = _positive_int(value)
    if number is not None:
        return number
    if isinstance(value, str):
        letters = value.strip().lstrip("$")
        if letters.isalpha():
            return _letters_to_column(letters)
    return None


def _letters_to_column(letters: str) -> int:
    number = 0
    for letter in letters.upper():
        number = number * 26 + ord(letter) - ord("A") + 1
    return number


def _column_to_letters(column: int) -> str:
    letters: list[str] = []
    while column:
        column, remainder = divmod(column - 1, 26)
        letters.append(chr(ord("A") + remainder))
    return "".join(reversed(letters))


def _clusters_for_bucket(items: list[_Finding]) -> list[_Cluster]:
    located: dict[tuple[int, int], list[_Finding]] = defaultdict(list)
    unlocated: list[_Finding] = []
    for item in items:
        if item.coordinate is None:
            unlocated.append(item)
        else:
            located[item.coordinate].append(item)

    clusters = _spatial_clusters(located)
    if unlocated:
        ordered = sorted(unlocated, key=_finding_sort_key)
        clusters.append(_Cluster(ordered, "unlocated", [ordered]))
    return sorted(clusters, key=_cluster_position_key)


def _spatial_clusters(
    located: Mapping[tuple[int, int], list[_Finding]],
) -> list[_Cluster]:
    points = sorted(located)
    if not points:
        return []

    point_index = {point: index for index, point in enumerate(points)}
    parents = list(range(len(points)))
    sizes = [1] * len(points)

    def find(index: int) -> int:
        while parents[index] != index:
            parents[index] = parents[parents[index]]
            index = parents[index]
        return index

    def union(left: int, right: int) -> None:
        left_root, right_root = find(left), find(right)
        if left_root == right_root:
            return
        if sizes[left_root] < sizes[right_root] or (
            sizes[left_root] == sizes[right_root] and left_root > right_root
        ):
            left_root, right_root = right_root, left_root
        parents[right_root] = left_root
        sizes[left_root] += sizes[right_root]

    for index, (row, column) in enumerate(points):
        for nearby_row in range(
            max(1, row - _NEARBY_ROW_GAP), row + _NEARBY_ROW_GAP + 1
        ):
            for nearby_column in range(
                max(1, column - _NEARBY_COLUMN_GAP),
                column + _NEARBY_COLUMN_GAP + 1,
            ):
                other = point_index.get((nearby_row, nearby_column))
                if other is not None and other < index:
                    union(index, other)

    components: dict[int, list[tuple[int, int]]] = defaultdict(list)
    for index, point in enumerate(points):
        components[find(index)].append(point)

    clusters: list[_Cluster] = []
    for component in components.values():
        members: list[_Finding] = []
        for point in sorted(component):
            members.extend(located[point])
        members.sort(key=_finding_sort_key)
        clusters.append(_Cluster(members, "spatial", [members]))
    return sorted(clusters, key=_cluster_position_key)


def _roll_up_clusters(clusters: list[_Cluster], maximum: int) -> list[_Cluster]:
    if len(clusters) <= maximum:
        return clusters

    ranked = sorted(
        clusters,
        key=lambda cluster: (
            -len(cluster.members),
            -_cluster_severity_rank(cluster),
            _cluster_position_key(cluster),
        ),
    )
    retained = ranked[: maximum - 1]
    folded = ranked[maximum - 1 :]
    members = sorted(
        (member for cluster in folded for member in cluster.members),
        key=_finding_sort_key,
    )
    parts = [part for cluster in folded for part in cluster.parts]
    retained.append(_Cluster(members, "rollup", parts))
    return sorted(retained, key=_cluster_position_key)


def _render_group(
    key: tuple[str, str, str | None, str | None],
    cluster: _Cluster,
    sample_limit: int,
) -> dict[str, Any]:
    category, code, sheet, period = key
    count = len(cluster.members)
    bounds = _bounds(cluster.members)
    cell_range = _a1_range(bounds)
    title = _representative_title(cluster.members, code)
    severity = _cluster_severity(cluster)
    samples = _select_samples(cluster, sample_limit)
    unlocated_count = sum(member.coordinate is None for member in cluster.members)
    area_count = len(cluster.parts)

    if cluster.kind == "rollup":
        summary = f"{count:,} findings consolidated from {area_count:,} smaller areas"
    elif cluster.kind == "unlocated":
        summary = f"{count:,} findings without cell coordinates"
    else:
        summary = f"{count:,} findings in {cell_range}"
    if sheet:
        summary += f" on {sheet}"
    if cluster.kind == "rollup" and unlocated_count:
        summary += f", including {unlocated_count:,} without coordinates"
    summary += "."

    return {
        "category": category,
        "code": code,
        "title": title,
        "severity": severity,
        "sheet": sheet,
        "period": period,
        "count": count,
        "range": cell_range,
        "bounding_range": cell_range,
        "bounds": bounds,
        "summary": summary,
        "samples": samples,
        "omitted_count": count - len(samples),
        "is_rollup": cluster.kind == "rollup",
        "cluster_kind": cluster.kind,
        "area_count": area_count,
        "unlocated_count": unlocated_count,
    }


def _representative_title(items: list[_Finding], code: str) -> str:
    titles = [
        str(item.data["title"])
        for item in items
        if item.data.get("title") is not None and str(item.data["title"]).strip()
    ]
    if titles:
        counts = Counter(titles)
        return min(counts, key=lambda title: (-counts[title], _sort_text(title)))
    fallback = code.replace("_", " ").replace("-", " ").strip()
    return fallback.title() or "Finding"


def _normalize_severity(value: Any) -> str:
    if value is None:
        return "info"
    token = str(value).strip().casefold().replace("-", "_").replace(" ", "_")
    aliases = {
        "fatal": "critical",
        "blocker": "critical",
        "severe": "critical",
        "error": "high",
        "failed": "high",
        "fail": "high",
        "major": "high",
        "warning": "medium",
        "warn": "medium",
        "moderate": "medium",
        "minor": "low",
        "notice": "info",
        "information": "info",
        "pass": "info",
        "ok": "info",
    }
    normalized = aliases.get(token, token)
    return normalized if normalized in _SEVERITY_RANK else "medium"


def _cluster_severity(cluster: _Cluster) -> str:
    severities = (_normalize_severity(item.data.get("severity")) for item in cluster.members)
    return max(severities, key=_SEVERITY_RANK.__getitem__, default="info")


def _cluster_severity_rank(cluster: _Cluster) -> int:
    return _SEVERITY_RANK[_cluster_severity(cluster)]


def _bounds(items: list[_Finding]) -> dict[str, int] | None:
    coordinates = [item.coordinate for item in items if item.coordinate is not None]
    if not coordinates:
        return None
    rows = [coordinate[0] for coordinate in coordinates]
    columns = [coordinate[1] for coordinate in coordinates]
    return {
        "min_row": min(rows),
        "min_column": min(columns),
        "max_row": max(rows),
        "max_column": max(columns),
    }


def _a1_range(bounds: Mapping[str, int] | None) -> str | None:
    if bounds is None:
        return None
    start = f"{_column_to_letters(bounds['min_column'])}{bounds['min_row']}"
    end = f"{_column_to_letters(bounds['max_column'])}{bounds['max_row']}"
    return start if start == end else f"{start}:{end}"


def _select_samples(cluster: _Cluster, limit: int) -> list[dict[str, Any]]:
    if limit == 0:
        return []
    parts = [sorted(part, key=_finding_sort_key) for part in cluster.parts]
    parts.sort(key=lambda part: _finding_sort_key(part[0]))
    selected: list[_Finding] = []
    offset = 0
    while len(selected) < limit:
        added = False
        for part in parts:
            if offset < len(part):
                selected.append(part[offset])
                added = True
                if len(selected) == limit:
                    break
        if not added:
            break
        offset += 1
    return [_sample_dict(item) for item in selected]


def _sample_dict(item: _Finding) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for field in _SAMPLE_FIELDS:
        if field in item.data:
            result[field] = item.data[field]
    if item.coordinate is not None:
        result.setdefault("row", item.row)
        result.setdefault("column", item.column)
        result.setdefault("cell", f"{_column_to_letters(item.column)}{item.row}")
    extra_fields = sorted(
        (field for field in item.data if field not in result), key=_sort_text
    )
    for field in extra_fields:
        result[field] = item.data[field]
    return result


def _base_key_sort_key(
    key: tuple[str, str, str | None, str | None],
) -> tuple[str, str, str, str]:
    return tuple(_sort_text(value) for value in key)  # type: ignore[return-value]


def _finding_sort_key(item: _Finding) -> tuple[Any, ...]:
    missing = 10**20
    return (
        item.row if item.row is not None else missing,
        item.column if item.column is not None else missing,
        _sort_text(item.data.get("cell")),
        _sort_text(item.data.get("kpi")),
        _sort_text(item.data.get("period")),
        _sort_text(item.data.get("detail")),
        _stable_value(item.data),
    )


def _cluster_position_key(cluster: _Cluster) -> tuple[Any, ...]:
    bounds = _bounds(cluster.members)
    missing = 10**20
    return (
        bounds["min_row"] if bounds else missing,
        bounds["min_column"] if bounds else missing,
        bounds["max_row"] if bounds else missing,
        bounds["max_column"] if bounds else missing,
        {"spatial": 0, "rollup": 1, "unlocated": 2}.get(cluster.kind, 3),
        _finding_sort_key(cluster.members[0]),
    )


def _group_sort_key(group: Mapping[str, Any]) -> tuple[Any, ...]:
    bounds = group.get("bounds")
    missing = 10**20
    return (
        -_SEVERITY_RANK.get(str(group.get("severity")), 0),
        _sort_text(group.get("category")),
        _sort_text(group.get("code")),
        _sort_text(group.get("sheet")),
        _sort_text(group.get("period")),
        bounds["min_row"] if bounds else missing,
        bounds["min_column"] if bounds else missing,
        1 if group.get("is_rollup") else 0,
        _sort_text(group.get("title")),
    )


def _sort_text(value: Any) -> str:
    if value is None:
        return ""
    text = value if isinstance(value, str) else str(value)
    return f"{text.casefold()}\0{text}"


def _stable_value(value: Any) -> str:
    if value is None:
        return "null"
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, int):
        return f"int:{value}"
    if isinstance(value, float):
        if math.isnan(value):
            return "float:nan"
        if math.isinf(value):
            return "float:+inf" if value > 0 else "float:-inf"
        return f"float:{value.hex()}"
    if isinstance(value, str):
        return f"str:{value}"
    if isinstance(value, bytes):
        return f"bytes:{value.hex()}"
    if isinstance(value, (datetime, date, time)):
        return f"{type(value).__name__}:{value.isoformat()}"
    if isinstance(value, Mapping):
        pairs = sorted(
            ((_stable_value(key), _stable_value(item)) for key, item in value.items()),
            key=lambda pair: pair[0],
        )
        return "map:{" + ",".join(f"{key}={item}" for key, item in pairs) + "}"
    if isinstance(value, (list, tuple)):
        return "seq:[" + ",".join(_stable_value(item) for item in value) + "]"
    if isinstance(value, (set, frozenset)):
        return "set:{" + ",".join(sorted(_stable_value(item) for item in value)) + "}"
    return f"{type(value).__module__}.{type(value).__qualname__}:{str(value)}"
