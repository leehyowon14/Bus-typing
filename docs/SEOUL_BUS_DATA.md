# 서울 버스 데이터

## 개요

Bus-typing의 첫 번째 대상 지역인 서울시 버스 데이터를 서울열린데이터광장의 공식 파일에서 수집해 정규화한다. 게임에서는 언제든 정류소 이름을 타이핑해 이동하므로 배차간격, 첫차·막차, 운행시간과 실시간 운행 여부는 수집 결과에 포함하지 않는다.

현재 저장된 데이터의 원본 기준일은 2026년 8월 4일이다.

## 데이터 출처

- [서울시 버스정류소 위치정보](https://data.seoul.go.kr/dataList/OA-15067/S/1/datasetView.do)
- [서울시 버스 노선 정보 조회](https://data.seoul.go.kr/dataList/OA-1095/S/1/datasetView.do)
- [서울시 버스운행노선 정보](https://data.seoul.go.kr/dataList/OA-15066/F/1/datasetView.do)

세 데이터는 서울특별시가 제공하며 공공누리 제1유형 조건에 따라 출처를 표시하면 상업적 이용과 변경이 가능하다. 원본 파일명, 기준일, 크기와 SHA-256은 `data/seoul/manifest.json`에 기록한다.

## 수집 결과

| 파일 | 행 수 | 용도 |
| --- | ---: | --- |
| `stops.csv` | 13,100 | 정류소 이름과 좌표 |
| `routes.csv` | 718 | 노선 식별 정보와 기점·종점 |
| `route_stops.csv` | 41,676 | 노선별 정류소 이동 순서 |
| `manifest.json` | - | 출처, 라이선스, 원본 해시와 품질 통계 |

### `stops.csv`

- `stop_id`: 서울시 버스 시스템 정류소 ID
- `ars_id`: 승객 안내용 정류소 번호
- `name`: 정류소명
- `longitude`, `latitude`: WGS84 경도와 위도
- `stop_type`: 원본 정류소 유형
- `source`: `stop_location` 또는 `route_stop`

서울시 노선은 서울 밖의 정류소도 지난다. 정류소 위치 파일에 없는 외곽 정류소 1,861개는 노선별 정류소 파일에서 보완했다. 따라서 모든 `route_stops.csv.stop_id`는 `stops.csv.stop_id`를 참조할 수 있다.

### `routes.csv`

- `route_id`, `route_name`: 노선 ID와 노선 번호
- `route_type`: 간선, 지선, 순환 등의 유형
- `origin`, `destination`: 기점과 종점
- `distance_km`: 원본이 제공하는 노선 거리
- `operator_names`: 공동 배차 업체를 `|`로 연결한 값
- `stop_count`: 노선의 정류소 행 수
- `first_stop_id`, `last_stop_id`: 수집된 순서의 첫 번째와 마지막 정류소 ID

운행시간이 비어 있는 활성 노선 57개도 제외하지 않고 포함했다. 노선의 포함 여부는 운행시간이 아니라 `route_stops.csv`에 이동 가능한 정류소 순서가 있는지를 기준으로 한다.

### `route_stops.csv`

- `route_id`: `routes.csv`의 노선 ID
- `sequence`: 원본의 정류소 순번
- `stop_id`: `stops.csv`의 정류소 ID

순번은 원본 값을 보존한다. 7개 노선에는 중간 순번이 비어 있지만, 중복 순번은 없으며 남아 있는 순번대로 정렬하면 다음 정류소를 계산할 수 있다.

## 다시 수집하기

Python 3.11 이상과 `uv`가 필요하다.

```shell
uv sync --all-groups
uv run collect-seoul-bus-data --output-dir data/seoul
```

원본 XLSX도 로컬에 보관하려면 다음 명령을 사용한다.

```shell
uv run collect-seoul-bus-data --output-dir data/seoul --raw-dir data/raw
```

`data/raw/`는 재현 가능한 바이너리 원본이므로 Git에서 제외한다. 수집기는 각 공식 데이터 페이지에서 날짜가 가장 최신인 XLSX를 선택하고, 다운로드 결과가 실제 XLSX인지 확인한 뒤 CSV를 생성한다.

## 검증 규칙

- 정류소 ID 중복 금지
- 노선 ID와 노선명 일대일 대응
- 노선 내 정류소 순번 중복 금지
- 모든 노선 정류소의 정류소·노선 참조 확인
- 필수 ID, 이름과 좌표 누락 금지
- 대한민국 범위를 벗어나는 좌표 거부
- 원본 한글 ARS ID의 앞자리 `0` 보존
- 운행시간·배차 데이터의 존재 여부와 무관하게 정류소 순서가 있는 노선 포함

노선 기본정보에는 있지만 정류소 순서가 없는 항목이 5개 있다. 이 항목은 운행시간 누락 때문이 아니라 이동 경로를 구성할 정류소 데이터가 없으므로 `routes.csv`에서는 제외하고 `manifest.json`의 `metadata_only_route_count`에 기록한다.
