from __future__ import annotations

import csv
import json
from datetime import UTC, datetime
from pathlib import Path

import pytest
from openpyxl import Workbook

from bus_typing_data.seoul import (
    DATASETS,
    DataValidationError,
    SourceFile,
    build_dataset,
    find_latest_download,
    normalize_data,
)


def _stop(
    stop_id: str = "100",
    ars_id: str = "1234",
    name: str = "서울역",
    longitude: str = "126.970",
    latitude: str = "37.550",
) -> dict[str, str]:
    return {
        "NODE_ID": stop_id,
        "ARS_ID": ars_id,
        "정류소명": name,
        "X좌표": longitude,
        "Y좌표": latitude,
        "정류소타입": "중앙차로",
    }


def _route_stop(
    sequence: str,
    stop_id: str,
    name: str,
    *,
    route_id: str = "R1",
    route_name: str = "100",
    ars_id: str = "1234",
) -> dict[str, str]:
    return {
        "ROUTE_ID": route_id,
        "노선명": route_name,
        "순번": sequence,
        "NODE_ID": stop_id,
        "ARS_ID": ars_id,
        "정류소명": name,
        "X좌표": "126.970",
        "Y좌표": "37.550",
    }


def _metadata(route_name: str = "100", operator: str = "서울교통") -> dict[str, str]:
    return {
        "업체명": operator,
        "노선번호": route_name,
        "유형": "간선",
        "기점명": "서울역",
        "종점명": "시청",
        "거리": "20",
    }


def _metadata_sheets(*rows: dict[str, str]) -> dict[str, list[dict[str, str]]]:
    return {"평일공동배차": list(rows)}


def _write_workbook(path: Path, sheets: dict[str, list[dict[str, str]]]) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for title, rows in sheets.items():
        worksheet = workbook.create_sheet(title)
        worksheet.append(list(rows[0]))
        for row in rows:
            worksheet.append(list(row.values()))
    workbook.save(path)


def test_find_latest_download_chooses_newest_matching_file() -> None:
    spec = DATASETS[0]
    page_html = """
    <span title="서울시버스정류소위치정보(20250101).xlsx"
      onclick="javascript:downloadFile('10');">old</span>
    <span title="unrelated.xlsx" onclick="javascript:downloadFile('99');">skip</span>
    <span title="서울시버스정류소위치정보(20260804).xlsx"
      onclick="javascript:downloadFile('57');">new</span>
    """

    result = find_latest_download(page_html, spec)

    assert result.filename == "서울시버스정류소위치정보(20260804).xlsx"
    assert result.sequence == 57
    assert result.source_date == "2026-08-04"


def test_find_latest_download_rejects_page_without_matching_file() -> None:
    with pytest.raises(DataValidationError, match="No downloadable workbook"):
        find_latest_download("<html></html>", DATASETS[0])


def test_normalize_data_builds_stop_union_and_reports_sequence_gap() -> None:
    stops = [_stop()]
    route_stops = [
        _route_stop("1", "100", "서울역"),
        _route_stop("3", "200", "시청", ars_id="20000"),
    ]
    metadata = _metadata_sheets(_metadata(), _metadata(operator="한성교통"))

    normalized_stops, routes, normalized_route_stops, result = normalize_data(
        stops, route_stops, metadata
    )

    assert len(normalized_stops) == 2
    assert normalized_stops[0]["ars_id"] == "01234"
    assert normalized_stops[1]["source"] == "route_stop"
    assert routes[0]["operator_names"] == "서울교통|한성교통"
    assert routes[0]["stop_count"] == 2
    assert normalized_route_stops[-1] == {"route_id": "R1", "sequence": 3, "stop_id": "200"}
    assert result.route_only_stop_count == 1
    assert result.routes_with_sequence_gaps == 1


def test_normalize_data_keeps_route_with_blank_operating_time() -> None:
    metadata = _metadata()
    metadata["유형"] = ""
    metadata["운행시간"] = ""

    _, routes, _, _ = normalize_data(
        [_stop()], [_route_stop("1", "100", "서울역")], _metadata_sheets(metadata)
    )

    assert len(routes) == 1
    assert routes[0]["route_type"] == ""
    assert "travel_time_minutes" not in routes[0]


@pytest.mark.parametrize(
    ("stops", "route_stops", "message"),
    [
        ([_stop(), _stop()], [_route_stop("1", "100", "서울역")], "Duplicate stop ID"),
        (
            [_stop(longitude="150")],
            [_route_stop("1", "100", "서울역")],
            "Out-of-range coordinate",
        ),
        (
            [_stop()],
            [_route_stop("1", "100", "서울역"), _route_stop("1", "200", "시청")],
            "Duplicate stop sequence",
        ),
    ],
)
def test_normalize_data_rejects_invalid_source_rows(
    stops: list[dict[str, str]], route_stops: list[dict[str, str]], message: str
) -> None:
    with pytest.raises(DataValidationError, match=message):
        normalize_data(stops, route_stops, _metadata_sheets(_metadata()))


def test_normalize_data_rejects_route_without_metadata() -> None:
    with pytest.raises(DataValidationError, match="Missing metadata for active route"):
        normalize_data(
            [_stop()],
            [_route_stop("1", "100", "서울역", route_name="없는노선")],
            _metadata_sheets(_metadata()),
        )


def test_build_dataset_writes_relational_csvs_and_manifest(tmp_path: Path) -> None:
    stops_path = tmp_path / "stops.xlsx"
    route_stops_path = tmp_path / "route-stops.xlsx"
    metadata_path = tmp_path / "metadata.xlsx"
    _write_workbook(stops_path, {"Data": [_stop()]})
    _write_workbook(
        route_stops_path,
        {"Data": [_route_stop("1", "100", "서울역"), _route_stop("2", "200", "시청")]},
    )
    _write_workbook(metadata_path, _metadata_sheets(_metadata()))
    sources = [
        SourceFile(
            dataset_key="stops",
            dataset_page="https://example.test/stops",
            filename="stops.xlsx",
            source_date="2026-08-04",
            sha256="abc",
            size_bytes=123,
        )
    ]
    output_dir = tmp_path / "output"

    result = build_dataset(
        {
            "stops": stops_path,
            "route_stops": route_stops_path,
            "route_metadata": metadata_path,
        },
        sources,
        output_dir,
        retrieved_at=datetime(2026, 8, 14, tzinfo=UTC),
    )

    assert result.stop_count == 2
    assert {path.name for path in output_dir.iterdir()} == {
        "manifest.json",
        "route_stops.csv",
        "routes.csv",
        "stops.csv",
    }
    with (output_dir / "stops.csv").open(encoding="utf-8", newline="") as source:
        assert len(list(csv.DictReader(source))) == 2
    manifest = json.loads((output_dir / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["retrieved_at"] == "2026-08-14T00:00:00+00:00"
    assert manifest["counts"]["route_count"] == 1
