"""Collect and normalize Seoul bus data from the Seoul Open Data Plaza."""

from __future__ import annotations

import argparse
import csv
import hashlib
import html
import json
import re
import shutil
import tempfile
from collections import defaultdict
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import asdict, dataclass
from datetime import UTC, date, datetime, time
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any
from urllib.parse import urlencode
from urllib.request import Request, urlopen

from openpyxl import load_workbook

DOWNLOAD_URL = "https://datafile.seoul.go.kr/bigfile/iot/inf/nio_download.do?useCache=false"
LICENSE_NAME = "공공누리 제1유형 (출처표시)"
LICENSE_URL = "https://www.kogl.or.kr/info/licenseType1.do"
USER_AGENT = "Bus-typing Seoul data collector/0.1"

FILE_LINK_PATTERN = re.compile(
    r'<span\s+title="(?P<filename>[^"]+)"\s+'
    r'onclick="javascript:downloadFile\(\'(?P<sequence>\d+)\'\);">'
)


class DataValidationError(ValueError):
    """Raised when a source workbook violates the expected data contract."""


@dataclass(frozen=True)
class DatasetSpec:
    key: str
    info_id: str
    info_sequence: int
    page_url: str
    filename_pattern: re.Pattern[str]


@dataclass(frozen=True)
class DownloadReference:
    filename: str
    sequence: int
    source_date: str


@dataclass(frozen=True)
class SourceFile:
    dataset_key: str
    dataset_page: str
    filename: str
    source_date: str
    sha256: str
    size_bytes: int


@dataclass(frozen=True)
class CollectionResult:
    stop_count: int
    route_count: int
    route_stop_count: int
    route_only_stop_count: int
    metadata_only_route_count: int
    routes_with_sequence_gaps: int


DATASETS = (
    DatasetSpec(
        key="stops",
        info_id="OA-15067",
        info_sequence=1,
        page_url="https://data.seoul.go.kr/dataList/OA-15067/S/1/datasetView.do",
        filename_pattern=re.compile(r"서울시버스정류소위치정보\((\d{8})\)\.xlsx"),
    ),
    DatasetSpec(
        key="route_stops",
        info_id="OA-1095",
        info_sequence=2,
        page_url="https://data.seoul.go.kr/dataList/OA-1095/S/1/datasetView.do",
        filename_pattern=re.compile(r"서울시버스노선별정류소정보\((\d{8})\)\.xlsx"),
    ),
    DatasetSpec(
        key="route_metadata",
        info_id="OA-15066",
        info_sequence=1,
        page_url="https://data.seoul.go.kr/dataList/OA-15066/F/1/datasetView.do",
        filename_pattern=re.compile(r"서울시버스노선기본정보\((\d{8})\)\.xlsx"),
    ),
)

STOP_COLUMNS = ("NODE_ID", "ARS_ID", "정류소명", "X좌표", "Y좌표", "정류소타입")
ROUTE_STOP_COLUMNS = (
    "ROUTE_ID",
    "노선명",
    "순번",
    "NODE_ID",
    "ARS_ID",
    "정류소명",
    "X좌표",
    "Y좌표",
)
ROUTE_METADATA_COLUMNS = (
    "업체명",
    "노선번호",
    "유형",
    "기점명",
    "종점명",
    "거리",
)


def find_latest_download(page_html: str, spec: DatasetSpec) -> DownloadReference:
    """Find the newest dated workbook link on a dataset page."""
    candidates: list[DownloadReference] = []
    for match in FILE_LINK_PATTERN.finditer(page_html):
        filename = html.unescape(match.group("filename"))
        filename_match = spec.filename_pattern.fullmatch(filename)
        if filename_match is None:
            continue
        raw_date = filename_match.group(1)
        parsed_date = datetime.strptime(raw_date, "%Y%m%d").date().isoformat()
        candidates.append(
            DownloadReference(
                filename=filename,
                sequence=int(match.group("sequence")),
                source_date=parsed_date,
            )
        )
    if not candidates:
        raise DataValidationError(f"No downloadable workbook found for {spec.key}")
    return max(candidates, key=lambda candidate: candidate.source_date)


def fetch_dataset_page(spec: DatasetSpec, *, timeout_seconds: float = 30.0) -> str:
    request = Request(spec.page_url, headers={"User-Agent": USER_AGENT})
    with urlopen(request, timeout=timeout_seconds) as response:  # noqa: S310 - fixed HTTPS URL
        content = bytes(response.read())
    return content.decode("utf-8")


def download_workbook(
    spec: DatasetSpec,
    reference: DownloadReference,
    destination: Path,
    *,
    timeout_seconds: float = 120.0,
) -> SourceFile:
    payload = urlencode(
        {
            "infId": spec.info_id,
            "seq": str(reference.sequence),
            "infSeq": str(spec.info_sequence),
        }
    ).encode("ascii")
    request = Request(
        DOWNLOAD_URL,
        data=payload,
        headers={"Referer": spec.page_url, "User-Agent": USER_AGENT},
        method="POST",
    )
    with urlopen(request, timeout=timeout_seconds) as response:  # noqa: S310 - fixed HTTPS URL
        content = response.read()
    if not content.startswith(b"PK"):
        raise DataValidationError(
            f"Downloaded content is not an XLSX workbook: {reference.filename}"
        )
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_bytes(content)
    return SourceFile(
        dataset_key=spec.key,
        dataset_page=spec.page_url,
        filename=reference.filename,
        source_date=reference.source_date,
        sha256=hashlib.sha256(content).hexdigest(),
        size_bytes=len(content),
    )


def _cell_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.isoformat(timespec="seconds")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.isoformat(timespec="minutes")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def read_workbook_sheets(path: Path) -> dict[str, list[dict[str, str]]]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    sheets: dict[str, list[dict[str, str]]] = {}
    try:
        for worksheet in workbook.worksheets:
            rows = worksheet.iter_rows(values_only=True)
            try:
                header = tuple(_cell_text(value) for value in next(rows))
            except StopIteration as error:
                raise DataValidationError(
                    f"Workbook sheet is empty: {path}:{worksheet.title}"
                ) from error
            if not all(header) or len(set(header)) != len(header):
                raise DataValidationError(f"Invalid header in {path}:{worksheet.title}")
            sheets[worksheet.title] = [
                dict(zip(header, (_cell_text(value) for value in row), strict=True))
                for row in rows
                if any(value is not None for value in row)
            ]
    finally:
        workbook.close()
    return sheets


def _require_columns(
    rows: Sequence[Mapping[str, str]], required: Sequence[str], label: str
) -> None:
    if not rows:
        raise DataValidationError(f"No rows found in {label}")
    missing = set(required) - set(rows[0])
    if missing:
        raise DataValidationError(f"Missing columns in {label}: {', '.join(sorted(missing))}")


def _required(row: Mapping[str, str], column: str, label: str) -> str:
    value = row[column].strip()
    if not value:
        raise DataValidationError(f"Empty {column} in {label}")
    return value


def _ars_id(value: str) -> str:
    normalized = value.strip()
    if normalized.isdigit() and len(normalized) < 5:
        return normalized.zfill(5)
    return normalized


def _coordinate(value: str, *, longitude: bool, label: str) -> str:
    try:
        coordinate = Decimal(value)
    except InvalidOperation as error:
        raise DataValidationError(f"Invalid coordinate in {label}: {value}") from error
    lower, upper = (124, 132) if longitude else (33, 39)
    if not Decimal(lower) <= coordinate <= Decimal(upper):
        raise DataValidationError(f"Out-of-range coordinate in {label}: {value}")
    normalized = format(coordinate.normalize(), "f")
    return "0" if normalized == "-0" else normalized


def _integer(value: str, column: str, label: str) -> int:
    try:
        parsed = int(value)
    except ValueError as error:
        raise DataValidationError(f"Invalid integer {column} in {label}: {value}") from error
    if parsed < 1:
        raise DataValidationError(f"Non-positive integer {column} in {label}: {value}")
    return parsed


def _unique_base_metadata(rows: Sequence[Mapping[str, str]], route_name: str) -> dict[str, str]:
    field_map = {
        "route_type": "유형",
        "origin": "기점명",
        "destination": "종점명",
        "distance_km": "거리",
    }
    result: dict[str, str] = {}
    for output_field, source_field in field_map.items():
        values = {row[source_field].strip() for row in rows if row[source_field].strip()}
        if len(values) != 1:
            if not values:
                result[output_field] = ""
                continue
            raise DataValidationError(
                f"Conflicting {source_field} values for route {route_name}: {sorted(values)}"
            )
        result[output_field] = values.pop()
    result["operator_names"] = "|".join(
        sorted({_required(row, "업체명", f"route metadata {route_name}") for row in rows})
    )
    return result


def _sequence_gap_count(route_stops: Sequence[Mapping[str, object]]) -> int:
    grouped: dict[str, list[int]] = defaultdict(list)
    for row in route_stops:
        grouped[str(row["route_id"])].append(int(str(row["sequence"])))
    gap_count = 0
    for route_id, sequences in grouped.items():
        ordered = sorted(sequences)
        if len(ordered) != len(set(ordered)):
            raise DataValidationError(f"Duplicate stop sequence for route {route_id}")
        expected = list(range(ordered[0], ordered[-1] + 1))
        if ordered != expected:
            gap_count += 1
    return gap_count


def normalize_data(
    stop_rows: Sequence[Mapping[str, str]],
    route_stop_rows: Sequence[Mapping[str, str]],
    metadata_sheets: Mapping[str, Sequence[Mapping[str, str]]],
) -> tuple[
    list[dict[str, object]],
    list[dict[str, object]],
    list[dict[str, object]],
    CollectionResult,
]:
    """Normalize the three official workbooks into relational CSV rows."""
    _require_columns(stop_rows, STOP_COLUMNS, "stops")
    _require_columns(route_stop_rows, ROUTE_STOP_COLUMNS, "route stops")
    if "평일공동배차" not in metadata_sheets:
        raise DataValidationError("Missing route metadata sheet: 평일공동배차")
    _require_columns(metadata_sheets["평일공동배차"], ROUTE_METADATA_COLUMNS, "평일공동배차")

    stops_by_id: dict[str, dict[str, object]] = {}
    for source_row in stop_rows:
        stop_id = _required(source_row, "NODE_ID", "stops")
        if stop_id in stops_by_id:
            raise DataValidationError(f"Duplicate stop ID: {stop_id}")
        stops_by_id[stop_id] = {
            "stop_id": stop_id,
            "ars_id": _ars_id(source_row["ARS_ID"]),
            "name": _required(source_row, "정류소명", f"stop {stop_id}"),
            "longitude": _coordinate(
                _required(source_row, "X좌표", f"stop {stop_id}"),
                longitude=True,
                label=f"stop {stop_id}",
            ),
            "latitude": _coordinate(
                _required(source_row, "Y좌표", f"stop {stop_id}"),
                longitude=False,
                label=f"stop {stop_id}",
            ),
            "stop_type": source_row["정류소타입"].strip(),
            "source": "stop_location",
        }

    route_names_by_id: dict[str, str] = {}
    route_stop_output: list[dict[str, object]] = []
    route_only_stop_count = 0
    route_stop_details: dict[str, tuple[str, str, str, str]] = {}
    for source_row in route_stop_rows:
        route_id = _required(source_row, "ROUTE_ID", "route stops")
        route_name = _required(source_row, "노선명", f"route {route_id}")
        existing_route_name = route_names_by_id.setdefault(route_id, route_name)
        if existing_route_name != route_name:
            raise DataValidationError(f"Conflicting names for route {route_id}")

        stop_id = _required(source_row, "NODE_ID", f"route {route_id}")
        route_stop_output.append(
            {
                "route_id": route_id,
                "sequence": _integer(source_row["순번"], "순번", f"route {route_id}"),
                "stop_id": stop_id,
            }
        )
        detail = (
            _ars_id(source_row["ARS_ID"]),
            _required(source_row, "정류소명", f"route stop {stop_id}"),
            _coordinate(
                _required(source_row, "X좌표", f"route stop {stop_id}"),
                longitude=True,
                label=f"route stop {stop_id}",
            ),
            _coordinate(
                _required(source_row, "Y좌표", f"route stop {stop_id}"),
                longitude=False,
                label=f"route stop {stop_id}",
            ),
        )
        existing_detail = route_stop_details.setdefault(stop_id, detail)
        if existing_detail != detail:
            raise DataValidationError(f"Conflicting route stop details for {stop_id}")
        if stop_id not in stops_by_id:
            stops_by_id[stop_id] = {
                "stop_id": stop_id,
                "ars_id": detail[0],
                "name": detail[1],
                "longitude": detail[2],
                "latitude": detail[3],
                "stop_type": "",
                "source": "route_stop",
            }
            route_only_stop_count += 1

    route_stop_output.sort(key=lambda row: (str(row["route_id"]), int(str(row["sequence"]))))
    sequence_gap_count = _sequence_gap_count(route_stop_output)

    weekday_rows = metadata_sheets["평일공동배차"]
    weekday_by_name: dict[str, list[Mapping[str, str]]] = defaultdict(list)
    for row in weekday_rows:
        weekday_by_name[_required(row, "노선번호", "weekday metadata")].append(row)

    route_stop_groups: dict[str, list[dict[str, object]]] = defaultdict(list)
    for normalized_route_stop in route_stop_output:
        route_stop_groups[str(normalized_route_stop["route_id"])].append(normalized_route_stop)

    routes: list[dict[str, object]] = []
    route_id_by_name = {route_name: route_id for route_id, route_name in route_names_by_id.items()}
    if len(route_id_by_name) != len(route_names_by_id):
        raise DataValidationError("A route name maps to more than one route ID")
    for route_id, route_name in sorted(route_names_by_id.items()):
        metadata_rows = weekday_by_name.get(route_name)
        if not metadata_rows:
            raise DataValidationError(f"Missing metadata for active route {route_name}")
        route_sequence = route_stop_groups[route_id]
        base = _unique_base_metadata(metadata_rows, route_name)
        routes.append(
            {
                "route_id": route_id,
                "route_name": route_name,
                **base,
                "stop_count": len(route_sequence),
                "first_stop_id": route_sequence[0]["stop_id"],
                "last_stop_id": route_sequence[-1]["stop_id"],
            }
        )

    metadata_names = set(weekday_by_name)
    active_names = set(route_id_by_name)
    result = CollectionResult(
        stop_count=len(stops_by_id),
        route_count=len(routes),
        route_stop_count=len(route_stop_output),
        route_only_stop_count=route_only_stop_count,
        metadata_only_route_count=len(metadata_names - active_names),
        routes_with_sequence_gaps=sequence_gap_count,
    )
    stops = sorted(stops_by_id.values(), key=lambda row: str(row["stop_id"]))
    return stops, routes, route_stop_output, result


def _write_csv(path: Path, fieldnames: Sequence[str], rows: Iterable[Mapping[str, object]]) -> None:
    with path.open("w", encoding="utf-8", newline="") as output:
        writer = csv.DictWriter(output, fieldnames=fieldnames, lineterminator="\n")
        writer.writeheader()
        writer.writerows(rows)


def build_dataset(
    workbook_paths: Mapping[str, Path],
    sources: Sequence[SourceFile],
    output_dir: Path,
    *,
    retrieved_at: datetime | None = None,
) -> CollectionResult:
    stop_sheets = read_workbook_sheets(workbook_paths["stops"])
    route_stop_sheets = read_workbook_sheets(workbook_paths["route_stops"])
    metadata_sheets = read_workbook_sheets(workbook_paths["route_metadata"])
    if "Data" not in stop_sheets or "Data" not in route_stop_sheets:
        raise DataValidationError("The stops and route-stops workbooks must contain a Data sheet")

    stops, routes, route_stops, result = normalize_data(
        stop_sheets["Data"], route_stop_sheets["Data"], metadata_sheets
    )
    retrieved = retrieved_at or datetime.now(UTC)
    manifest = {
        "schema_version": 1,
        "retrieved_at": retrieved.astimezone(UTC).isoformat(timespec="seconds"),
        "license": {"name": LICENSE_NAME, "url": LICENSE_URL},
        "sources": [asdict(source) for source in sources],
        "counts": asdict(result),
    }

    output_dir.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="seoul-data-", dir=output_dir.parent) as temporary:
        staging = Path(temporary)
        _write_csv(
            staging / "stops.csv",
            ("stop_id", "ars_id", "name", "longitude", "latitude", "stop_type", "source"),
            stops,
        )
        _write_csv(
            staging / "routes.csv",
            (
                "route_id",
                "route_name",
                "route_type",
                "origin",
                "destination",
                "distance_km",
                "operator_names",
                "stop_count",
                "first_stop_id",
                "last_stop_id",
            ),
            routes,
        )
        _write_csv(staging / "route_stops.csv", ("route_id", "sequence", "stop_id"), route_stops)
        (staging / "manifest.json").write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        output_dir.mkdir(parents=True, exist_ok=True)
        for staged_file in staging.iterdir():
            staged_file.replace(output_dir / staged_file.name)
    return result


def collect(output_dir: Path, raw_dir: Path | None = None) -> CollectionResult:
    with tempfile.TemporaryDirectory(prefix="seoul-source-") as temporary:
        temporary_dir = Path(temporary)
        workbook_paths: dict[str, Path] = {}
        sources: list[SourceFile] = []
        for spec in DATASETS:
            page_html = fetch_dataset_page(spec)
            reference = find_latest_download(page_html, spec)
            destination = temporary_dir / reference.filename
            source = download_workbook(spec, reference, destination)
            workbook_paths[spec.key] = destination
            sources.append(source)
            if raw_dir is not None:
                raw_dir.mkdir(parents=True, exist_ok=True)
                shutil.copy2(destination, raw_dir / reference.filename)
        return build_dataset(workbook_paths, sources, output_dir)


def _parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("data/seoul"),
        help="Directory for normalized CSV files and manifest (default: data/seoul)",
    )
    parser.add_argument(
        "--raw-dir",
        type=Path,
        help="Optional directory in which to keep the downloaded source workbooks",
    )
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None) -> int:
    args = _parse_args(argv)
    result = collect(args.output_dir, args.raw_dir)
    print(json.dumps(asdict(result), ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
