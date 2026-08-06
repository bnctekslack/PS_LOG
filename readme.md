---
marp: true
title: "PS_ELOG Battery Stage Marker"
description: "엑셀 전지 시험 로그에서 충·방전 단계를 자동 태깅하고 필터링하는 파이썬 스크립트"
paginate: true
lang: ko
---

<!-- _class: lead -->
# PS_ELOG Battery Stage Marker
### 엑셀 시험 로그에 충·방전 단계를 자동 태깅하기
- `PS_ELOG_battery_stage_marker.py`는 전지 시험 로그(.xlsx)에 구간 라벨, 색상, 필터를 한 번에 입힌다.
- 방대한 로그에서 특정 구간만 추출해야 할 때 반복 수동 작업을 없애는 것이 핵심 가치다.

---

## 처리 파이프라인 한눈에
1. **입력 수집**: 인자로 주어진 파일 또는 폴더 내 비마킹 `.xlsx`를 정렬해 선택.
2. **시트 준비**: 지정 시트(or active)를 열고 V~X 열 헤더를 Stage/Mode/Flag 용도로 초기화.
3. **데이터 범위 찾기**: J열(배터리 모드)에서 실데이터가 시작/끝나는 행을 계산.
4. **구간 태깅**: 동일 모드 연속 행을 묶어 시작·끝 행에 텍스트 라벨과 색깔을 부여.
5. **CC/CV 세부 표시**: I열 모드 코드(CC/CV)에 따라 하위 구간을 다시 라벨링.
6. **필터 & 출력**: X열에 수식을 넣고 오토필터 TRUE만 남기도록 설정 후 `_marked` 결과 저장.

Notes: 이 구조를 슬라이드 서두에서 설명하면 전체 흐름이 파악된다.

---

## 처리 파이프라인 한눈에

![width:1050](assets/pipeline_flow.png)

---

## 데이터 범위 탐색 (find_data_bounds)
- `find_data_bounds(ws, col_idx, start_row)`는 지정 열(J)에서 첫 실데이터 행과 마지막 행을 찾는다.
- 공백/None을 스킵하고 값이 있는 마지막 행을 업데이트 → 이후 루프의 안전한 경계를 제공.
- 시작 행이 없으면 즉시 저장만 하고 종료하여 불필요한 연산을 피한다.

```python
first_row, last_row = find_data_bounds(ws, col_j, start_row)
if first_row is None:
    wb.save(output_path)
    return
```

Notes: 스크립트가 빈 로그에서도 실패하지 않는 이유를 강조.

---

## 충·방전 스테이지 마킹
- I열/ J열을 읽으며 같은 모드가 이어지는 구간을 `seg_start ~ seg_end`로 묶는다.
- `charge`면 `cs# / ce#`, `discharge`면 `ds# / de#` 텍스트를 V열에 기록.
- 첫/끝 행 전체를 노랑(충전)·주황(방전)으로 칠해 시각적으로 눈에 띄게 만든다.

```python
if mode.lower() == "charge":
    stage_c += 1
    ws.cell(row=seg_start, column=col_v).value = f"cs{stage_c}"
    fill_row(ws, seg_start, yellow, max_col)
```

Notes: 구간이 바뀌면 연속성이 끊기며 새 index가 생긴다는 점을 언급.

---

## 충·방전 스테이지 마킹 예

![height:420](assets/stage_marking.png)

---

## CC/CV 하위 단계 라벨
- 계측 장비가 쓰는 I열 코드 `16576(CC)`, `16704(CV)` 또는 문자열 `CC/CV`를 모두 지원.
- 동일한 배터리 모드에서 label이 바뀔 때까지만 확장해 `"{label} start/end"`를 W열에 작성.
- 충·방전 블록 안에서 CC→CV 전환 시 공정의 세부 구간을 빠르게 찾을 수 있다.

Notes: 장비마다 코드 체계가 달라도 `mode_label` 함수만 조정하면 확장 가능함을 강조.

---

## 필터 및 자동 계산
- X열에는 `=OR(V{r}<>"", W{r}<>"")` 수식을 넣어 라벨이 있는 행만 TRUE가 된다.
- `ws.auto_filter.ref`를 V~X 범위로 지정하고 TRUE만 남기도록 필터 조건 추가.
- 결과 파일을 열면 이미 관심 구간만 추려진 상태라 후속 분석 시간을 절약한다.

Notes: 필터 설정 덕분에 마크된 행만 빠르게 모아서 복사/그래프화 가능.

---

## CLI 사용 패턴
- 기본 실행: `python PS_ELOG_battery_stage_marker.py` → 현재 폴더의 모든 로그를 일괄 처리.
- 특정 파일: `python ... sheet "Cycle1" --start-row 5 input1.xlsx input2.xlsx`
- 출력은 원본명 뒤에 `_marked`가 붙으며, 이미 처리된 파일은 (이름 규칙 덕에) 다시 건드리지 않음.
- 유효하지 않은 경로는 경고만 출력하고 나머지 파일은 계속 진행하여 배치 작업에 안전하다.

Notes: 실사용자에게 필요한 명령어 예시를 넣어 즉시 복사해 쓸 수 있도록 구성.

---

## 유지보수 & 확장 아이디어
- Stage 컬러/라벨 규칙을 설정 파일로 분리하면 장비별 커스터마이징이 쉬워진다.
- `mode_label` 매핑을 딕셔너리로 전환하면 코드/문자열 추가가 수월하다.
- 향후 SOC, 전압 등 다른 조건을 기반으로 자동 주석을 추가하도록 훅을 열어둘 수 있다.
- 단위 테스트: `openpyxl.Workbook()` 목 객체로 구간 계산 로직만 분리해 검증하면 회귀를 막을 수 있다.

Notes: 슬라이드 마지막에서 팀에 다음 액션을 제안하여 토론을 유도.
