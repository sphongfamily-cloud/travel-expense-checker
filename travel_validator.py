from __future__ import annotations

import math
import re
from dataclasses import dataclass
from datetime import date, datetime, time
from io import BytesIO
from typing import Any, Iterable

import pandas as pd
from openpyxl import load_workbook
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows

try:
    from pypdf import PdfReader
except ModuleNotFoundError:
    try:
        from PyPDF2 import PdfReader
    except ModuleNotFoundError:
        PdfReader = None

try:
    import fitz
except ModuleNotFoundError:
    fitz = None


ERROR_FILL = PatternFill(fill_type="solid", fgColor="FFC7CE")
WARN_FILL = PatternFill(fill_type="solid", fgColor="FFEB9C")

ERROR = "오류"
WARN = "주의"
OK = "정상"

DAILY_ALLOWANCE_IN_CITY = 20_000
DAILY_ALLOWANCE_OUT_CITY = 25_000
MEAL_ALLOWANCE = 8_000

FUEL_EFFICIENCY_LABELS = {
    "휘발유": "연비(km/L)",
    "경유": "연비(km/L)",
    "LPG_부탄": "연비(km/L)",
    "LPG_프로판": "연비(km/L)",
    "하이브리드_휘발유": "연비(km/L)",
    "하이브리드_경유": "연비(km/L)",
    "플러그인_휘발유": "연비(km/L)",
    "플러그인_경유": "연비(km/L)",
    "전기": "전비(km/kwh)",
    "플러그인_전기": "전비(km/kwh)",
    "수소": "연비(km/kg)",
}

DEFAULT_EFFICIENCY = {
    "휘발유": 12.0,
    "경유": 13.0,
    "LPG_부탄": 9.0,
    "LPG_프로판": 9.0,
    "하이브리드_휘발유": 16.0,
    "하이브리드_경유": 17.0,
    "플러그인_휘발유": 15.0,
    "플러그인_경유": 16.0,
    "전기": 5.0,
    "플러그인_전기": 5.0,
    "수소": 90.0,
}

MEAL_WINDOWS = {
    "조식": (time(8, 0), time(9, 0)),
    "중식": (time(12, 0), time(13, 0)),
    "석식": (time(18, 0), time(19, 0)),
}


FIELD_CANDIDATES = {
    "employee": ["성명", "직원명", "이름", "출장자", "신청자"],
    "trip_date": ["출장일", "일자", "날짜", "출장일자"],
    "trip_type": ["출장구분", "구분", "여비구분", "출장유형"],
    "destination": ["목적지", "출장지", "행선지", "지역"],
    "transport": ["교통수단", "교통편", "이동수단"],
    "official_car": ["관용차사용", "관용차", "공용차량", "관용차여부"],
    "vehicle_cost": ["차량운행비", "차량비", "자동차운임", "운행비"],
    "daily_allowance": ["일비", "출장일비"],
    "meal_allowance": ["식비", "식대"],
    "distance": ["거리", "운행거리", "왕복거리", "km", "주행거리"],
    "fuel_type": ["유종구분", "유종", "연료"],
    "fuel_price": ["유가", "단가", "가격"],
    "efficiency_type": ["연비구분", "전비구분"],
    "efficiency": ["연비", "전비", "효율"],
    "request_start": ["출장시작일시", "신청시작", "신청시작시간", "출장시작시간", "시작시간"],
    "request_end": ["출장종료일시", "신청종료", "신청종료시간", "출장종료시간", "종료시간"],
    "actual_out": ["외출시간", "실제외출", "출발시간", "외출"],
    "actual_return": ["복귀시간", "실제복귀", "도착시간", "복귀"],
    "work_start": ["근무시작시간", "근무시작", "출근시간"],
    "work_end": ["근무종료시간", "근무종료", "퇴근시간"],
    "meal_provided": ["식사제공", "식사 제공", "제공식사"],
    "meeting_expense": ["회의비사용", "회의비 사용", "회의비"],
    "status_note": ["검증상태", "상태"],
    "reason_note": ["오류사유", "검증사유", "사유"],
}


@dataclass
class Finding:
    row_index: int
    field: str
    severity: str
    message: str
    expected: Any | None = None
    actual: Any | None = None


def read_excel(uploaded_file: Any, sheet_name: str | int | None = 0) -> pd.DataFrame:
    if hasattr(uploaded_file, "seek"):
        uploaded_file.seek(0)
    raw = pd.read_excel(uploaded_file, sheet_name=sheet_name, header=None)
    parsed = parse_known_excel_form(raw, str(sheet_name))
    if parsed is not None:
        return parsed
    if hasattr(uploaded_file, "seek"):
        uploaded_file.seek(0)
    return pd.read_excel(uploaded_file, sheet_name=sheet_name)


def parse_known_excel_form(raw: pd.DataFrame, sheet_name: str) -> pd.DataFrame | None:
    text = " ".join(str(value) for value in raw.head(8).fillna("").to_numpy().ravel())
    if "여 비 지 급 명 세 서" in text or "출장정보" in text:
        return parse_travel_payment_form(raw)
    if "근태보고" in text or ("근무일자" in text and "외출" in text and "복귀" in text):
        return parse_attendance_form(raw)
    return None


def parse_travel_payment_form(raw: pd.DataFrame) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []
    for idx in range(len(raw)):
        seq = raw.iat[idx, 1] if raw.shape[1] > 1 else None
        if to_number(seq) is None:
            continue
        if clean_text(seq) == "0":
            continue
        actual_row = raw.iloc[idx + 1] if idx + 1 < len(raw) else pd.Series(dtype=object)
        current = raw.iloc[idx]
        trip_date = get_pos(current, 5)
        request_start = combine_date_time(trip_date, get_pos(current, 10))
        request_end = combine_date_time(trip_date, get_pos(current, 11))
        actual_out = get_pos(actual_row, 10) if clean_text(get_pos(actual_row, 9)) == "실제시간" else None
        actual_return = get_pos(actual_row, 11) if clean_text(get_pos(actual_row, 9)) == "실제시간" else None
        rows.append(
            {
                "순번": int(to_number(seq) or 0),
                "소속": get_pos(current, 2),
                "직책": get_pos(current, 3),
                "성명": get_pos(current, 4),
                "출장일": trip_date,
                "출발지": get_pos(current, 6),
                "경유지": get_pos(current, 7),
                "목적지": get_pos(current, 8),
                "신청 시작시간": request_start,
                "신청 종료시간": request_end,
                "외출시간": actual_out,
                "복귀시간": actual_return,
                "복명보고 외출": get_pos(current, 12),
                "복명보고 복귀": get_pos(current, 13),
                "출장구분": get_pos(current, 14),
                "시간구분": get_pos(current, 15),
                "식사제공": collect_meal_flags(current),
                "교통수단": get_pos(current, 22),
                "유종구분": get_pos(current, 23),
                "연비구분": get_pos(current, 24),
                "거리": get_pos(current, 25),
                "유가": get_pos(current, 26),
                "연비": get_pos(current, 27),
                "차량운행비": get_pos(current, 28),
                "운임": get_pos(current, 30),
                "식비": get_pos(current, 31),
                "숙박료": get_pos(current, 32),
                "일비": get_pos(current, 33),
                "계": get_pos(current, 34),
                "청구액": get_pos(current, 35),
            }
        )
    return pd.DataFrame(rows)


def parse_attendance_form(raw: pd.DataFrame) -> pd.DataFrame:
    header_idx = None
    for idx in range(min(len(raw), 20)):
        row_text = " ".join(str(value) for value in raw.iloc[idx].fillna("").to_list())
        if "근무일자" in row_text and "외출" in row_text and "복귀" in row_text:
            header_idx = idx
            break
    if header_idx is None:
        return raw
    headers = [clean_text(value) or f"컬럼{idx + 1}" for idx, value in enumerate(raw.iloc[header_idx].to_list())]
    data = raw.iloc[header_idx + 1 :].copy()
    data.columns = headers
    data = data.dropna(how="all")
    rename_map = {
        "이름": "성명",
        "근무일자": "출장일",
        "출근": "근무시작시간",
        "퇴근": "근무종료시간",
        "외출": "외출시간",
        "복귀": "복귀시간",
    }
    return data.rename(columns=rename_map)


def get_pos(row: pd.Series, pos: int) -> Any:
    if pos >= len(row):
        return None
    value = row.iloc[pos]
    return None if is_blank(value) else value


def combine_date_time(date_value: Any, time_value: Any) -> datetime | None:
    parsed_date = to_date(date_value)
    parsed_time = to_time(time_value)
    if parsed_date and parsed_time:
        return datetime.combine(parsed_date, parsed_time)
    return None


def collect_meal_flags(row: pd.Series) -> str:
    flags: list[str] = []
    if to_number(get_pos(row, 16)):
        flags.append("행사")
    if to_number(get_pos(row, 18)):
        flags.append("회의")
    if to_number(get_pos(row, 20)):
        flags.append("특매비")
    return ", ".join(flags)


def read_pdf_text(uploaded_files: Iterable[Any] | None) -> str:
    texts: list[str] = []
    for uploaded in uploaded_files or []:
        try:
            uploaded.seek(0)
            if PdfReader is not None:
                reader = PdfReader(uploaded)
                for page in reader.pages:
                    texts.append(page.extract_text() or "")
            elif fitz is not None:
                pdf_bytes = uploaded.read()
                with fitz.open(stream=pdf_bytes, filetype="pdf") as document:
                    for page in document:
                        texts.append(page.get_text("text") or "")
        except Exception:
            continue
    return "\n".join(texts)


def read_pdf_path_text(path: str) -> str:
    texts: list[str] = []
    if PdfReader is not None:
        reader = PdfReader(path)
        for page in reader.pages:
            texts.append(page.extract_text() or "")
        return "\n".join(texts)
    if fitz is not None:
        with fitz.open(path) as document:
            for page in document:
                texts.append(page.get_text("text") or "")
    return "\n".join(texts)


def extract_time_candidates(text: str) -> list[time]:
    candidates: list[time] = []
    for hour, minute in re.findall(r"(?<!\d)([01]?\d|2[0-3])[:시]\s*([0-5]\d)", text):
        candidates.append(time(int(hour), int(minute)))
    return candidates


def extract_trip_request_data(text: str) -> dict[str, Any]:
    rows = extract_trip_request_rows(text)
    if rows:
        return rows[0]

    cleaned = normalize_pdf_text(text)
    if not cleaned:
        return {}

    extracted: dict[str, Any] = {}
    patterns = {
        "employee": [r"(?:성명|출장자|신청자)\s*[:：]?\s*([가-힣A-Za-z]{2,20})"],
        "destination": [r"(?:출장지|목적지|행선지|방문지)\s*[:：]?\s*([^\n\r]{2,80})"],
        "trip_type": [r"(?:출장구분|출장유형|구분)\s*[:：]?\s*([^\n\r]{2,40})"],
        "transport": [r"(?:교통수단|교통편|이동수단)\s*[:：]?\s*([^\n\r]{1,40})"],
        "distance": [r"(?:거리|운행거리|왕복거리|주행거리)\s*[:：]?\s*([0-9,.]+)\s*(?:km|㎞)"],
        "fuel_type": [
            r"(휘발유|경유|LPG_부탄|LPG_프로판|하이브리드_휘발유|하이브리드_경유|플러그인_휘발유|플러그인_경유|전기|플러그인_전기|수소)"
        ],
        "meal_provided": [r"(?:식사제공|식사 제공|제공식사)\s*[:：]?\s*([^\n\r]{1,40})"],
        "meeting_expense": [r"(?:회의비사용|회의비 사용|회의비)\s*[:：]?\s*([^\n\r]{1,40})"],
    }
    for field, field_patterns in patterns.items():
        value = first_match(cleaned, field_patterns)
        if value:
            extracted[field] = tidy_pdf_value(value)

    start_dt, end_dt = extract_trip_datetimes(cleaned)
    if start_dt:
        extracted["request_start"] = start_dt
        extracted["trip_date"] = start_dt.date()
    if end_dt:
        extracted["request_end"] = end_dt

    if not extracted.get("trip_type"):
        extracted["trip_type"] = infer_trip_type(cleaned, extracted.get("destination", ""))
    if not extracted.get("transport"):
        extracted["transport"] = infer_transport(cleaned)

    destination = clean_text(extracted.get("destination"))
    if destination:
        extracted["destination"] = trim_label_noise(destination)
    return {field: value for field, value in extracted.items() if not is_blank(value)}


def extract_trip_request_rows(text: str) -> list[dict[str, Any]]:
    cleaned = normalize_pdf_text(text)
    if not cleaned:
        return []

    rows: list[dict[str, Any]] = []
    blocks = re.split(r"(?=출\s*장\s*신\s*청\s*서)", cleaned)
    for block in blocks:
        lines = [line.strip() for line in block.splitlines() if line.strip()]
        if not lines:
            continue
        section_type = extract_section_trip_type(block)
        date_indexes = [
            idx
            for idx, line in enumerate(lines)
            if re.search(r"\d{4}[.\-/]\d{1,2}[.\-/]\d{1,2}\s*~", line)
        ]
        for date_idx in date_indexes:
            row = parse_request_row_from_lines(lines, date_idx, section_type)
            if row:
                rows.append(row)
    return rows


def apply_trip_request_autofill(
    travel_df: pd.DataFrame,
    mapping: dict[str, str | None],
    request_data: dict[str, Any],
    overwrite: bool = False,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    updated_df = travel_df.copy()
    changes: list[dict[str, Any]] = []
    if not request_data:
        return updated_df, pd.DataFrame(columns=["행번호", "항목", "컬럼", "입력값"])

    target_rows = list(updated_df.index)
    if not target_rows:
        updated_df.loc[0] = {column: None for column in updated_df.columns}
        target_rows = [0]

    for row_index in target_rows:
        for field, value in request_data.items():
            column = mapping.get(field)
            if not column or column not in updated_df.columns:
                continue
            current = updated_df.at[row_index, column]
            if overwrite or is_blank(current):
                if updated_df[column].dtype != "object":
                    updated_df[column] = updated_df[column].astype(object)
                updated_df.at[row_index, column] = value
                changes.append(
                    {
                        "행번호": row_index + 2,
                        "항목": display_field(field),
                        "컬럼": column,
                        "입력값": value,
                    }
                )
    return updated_df, pd.DataFrame(changes, columns=["행번호", "항목", "컬럼", "입력값"])


def apply_trip_request_rows_autofill(
    travel_df: pd.DataFrame,
    mapping: dict[str, str | None],
    request_rows: list[dict[str, Any]],
    overwrite: bool = False,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    updated_df = travel_df.copy()
    changes: list[dict[str, Any]] = []
    if not request_rows:
        return updated_df, pd.DataFrame(columns=["행번호", "항목", "컬럼", "입력값"])

    while len(updated_df) < len(request_rows):
        updated_df.loc[len(updated_df)] = {column: None for column in updated_df.columns}

    for row_index, request_data in enumerate(request_rows):
        for field, value in request_data.items():
            column = mapping.get(field)
            if not column or column not in updated_df.columns:
                continue
            current = updated_df.at[row_index, column]
            if overwrite or is_blank(current):
                if updated_df[column].dtype != "object":
                    updated_df[column] = updated_df[column].astype(object)
                updated_df.at[row_index, column] = value
                changes.append(
                    {
                        "행번호": row_index + 2,
                        "항목": display_field(field),
                        "컬럼": column,
                        "입력값": value,
                    }
                )
    return updated_df, pd.DataFrame(changes, columns=["행번호", "항목", "컬럼", "입력값"])


def detect_columns(columns: Iterable[Any]) -> dict[str, str | None]:
    normalized = {str(col).strip(): col for col in columns}
    mapping: dict[str, str | None] = {}
    for field, candidates in FIELD_CANDIDATES.items():
        match = None
        for candidate in candidates:
            for label, original in normalized.items():
                compact_label = re.sub(r"\s+", "", label)
                compact_candidate = re.sub(r"\s+", "", candidate)
                if compact_candidate == compact_label:
                    match = str(original)
                    break
            if match:
                break
        if not match:
            for candidate in candidates:
                for label, original in normalized.items():
                    compact_label = re.sub(r"\s+", "", label)
                    compact_candidate = re.sub(r"\s+", "", candidate)
                    if compact_candidate in compact_label:
                        match = str(original)
                        break
                if match:
                    break
        mapping[field] = match
    return mapping


def build_fuel_price_map(fuel_df: pd.DataFrame | None, mapping: dict[str, str | None]) -> dict[str, float]:
    if fuel_df is None or fuel_df.empty:
        return {}
    fuel_col = mapping.get("fuel_type") or detect_columns(fuel_df.columns).get("fuel_type")
    price_col = mapping.get("fuel_price") or detect_columns(fuel_df.columns).get("fuel_price")
    if not fuel_col or not price_col or fuel_col not in fuel_df.columns or price_col not in fuel_df.columns:
        return {}
    result = {}
    for _, row in fuel_df.iterrows():
        fuel = clean_text(row.get(fuel_col))
        price = to_number(row.get(price_col))
        if fuel and price is not None:
            result[fuel] = price
    return result


def validate_travel_sheet(
    travel_df: pd.DataFrame,
    travel_mapping: dict[str, str | None],
    attendance_df: pd.DataFrame | None = None,
    attendance_mapping: dict[str, str | None] | None = None,
    fuel_prices: dict[str, float] | None = None,
    report_text: str = "",
) -> tuple[pd.DataFrame, list[Finding]]:
    findings: list[Finding] = []
    fuel_prices = fuel_prices or {}
    attendance_mapping = attendance_mapping or {}
    report_times = extract_time_candidates(report_text)

    for row_index, row in travel_df.iterrows():
        merged = merge_attendance(row, attendance_df, travel_mapping, attendance_mapping)
        row_findings = validate_row(
            row=row,
            row_index=row_index,
            mapping=travel_mapping,
            attendance=merged,
            fuel_prices=fuel_prices,
            report_times=report_times,
        )
        findings.extend(row_findings)

    result_df = travel_df.copy()
    result_df["검증상태"] = OK
    result_df["오류사유"] = ""
    grouped: dict[int, list[Finding]] = {}
    for finding in findings:
        grouped.setdefault(finding.row_index, []).append(finding)

    for row_index, row_findings in grouped.items():
        severities = {finding.severity for finding in row_findings}
        result_df.at[row_index, "검증상태"] = ERROR if ERROR in severities else WARN
        result_df.at[row_index, "오류사유"] = "; ".join(f.message for f in row_findings)

    return result_df, findings


def validate_row(
    row: pd.Series,
    row_index: int,
    mapping: dict[str, str | None],
    attendance: dict[str, Any],
    fuel_prices: dict[str, float],
    report_times: list[time],
) -> list[Finding]:
    findings: list[Finding] = []
    required = ["trip_type", "destination", "transport", "request_start", "request_end"]
    for field in required:
        value = get_value(row, mapping, field)
        if is_blank(value):
            findings.append(Finding(row_index, field, ERROR, f"{display_field(field)} 입력누락"))

    trip_type = clean_text(get_value(row, mapping, "trip_type"))
    destination = clean_text(get_value(row, mapping, "destination"))
    transport = clean_text(get_value(row, mapping, "transport"))
    is_outside = "청주" not in destination if destination else False
    is_external_lecture = "외부강의" in trip_type
    is_leave = "휴가" in trip_type
    is_external_only = is_external_lecture and "관내" not in trip_type and "관외" not in trip_type
    is_inside_external = "관내" in trip_type and is_external_lecture
    is_outside_external = "관외" in trip_type and is_external_lecture
    use_actual_time = is_inside_external or is_outside_external
    is_private_car = "자차" in transport or "자가" in transport or "개인" in transport
    official_car = yes(get_value(row, mapping, "official_car")) or "관용" in transport

    request_start = to_datetime(get_value(row, mapping, "request_start"), row, mapping)
    request_end = to_datetime(get_value(row, mapping, "request_end"), row, mapping)
    actual_out = resolve_actual_time(get_value(row, mapping, "actual_out"), report_times, first=True)
    actual_return = resolve_actual_time(get_value(row, mapping, "actual_return"), report_times, first=False)
    work_start = to_time(attendance.get("work_start") or get_value(row, mapping, "work_start"))
    work_end = to_time(attendance.get("work_end") or get_value(row, mapping, "work_end"))

    if attendance.get("actual_out") is not None:
        actual_out = to_time(attendance["actual_out"]) or actual_out
    if attendance.get("actual_return") is not None:
        actual_return = to_time(attendance["actual_return"]) or actual_return

    check_time_boundaries(
        findings,
        row_index,
        request_start,
        request_end,
        actual_out,
        actual_return,
        work_start,
        work_end,
    )

    if is_external_only:
        assert_zero(findings, row_index, row, mapping, "daily_allowance", "외부강의 단독은 여비 지급 대상이 아닙니다")
        assert_zero(findings, row_index, row, mapping, "meal_allowance", "외부강의 단독은 식비 지급 대상이 아닙니다")
        assert_zero(findings, row_index, row, mapping, "vehicle_cost", "외부강의 단독은 차량운행비 지급 대상이 아닙니다")
        return findings

    expected_daily = expected_daily_allowance(
        is_outside=is_outside or "관외" in trip_type,
        official_car=official_car,
        request_start=request_start,
        request_end=request_end,
        actual_out=actual_out,
        actual_return=actual_return,
        use_actual_time=use_actual_time,
    )
    compare_money(findings, row_index, row, mapping, "daily_allowance", expected_daily, "일비가 규정 계산액과 다릅니다")

    expected_meal = expected_meal_allowance(
        request_start=request_start,
        request_end=request_end,
        actual_out=actual_out,
        actual_return=actual_return,
        use_actual_time=True,
        excluded_meals=parse_meal_flags(get_value(row, mapping, "meal_provided"))
        | parse_meal_flags(get_value(row, mapping, "meeting_expense")),
    )
    compare_money(findings, row_index, row, mapping, "meal_allowance", expected_meal, "식비가 실제 출장시간 기준 계산액과 다릅니다")

    expected_vehicle = expected_vehicle_cost(
        is_outside=is_outside or "관외" in trip_type,
        is_outside_external=is_outside_external,
        is_private_car=is_private_car,
        is_leave=is_leave,
        is_external_only=is_external_only,
        distance=to_number(get_value(row, mapping, "distance")),
        fuel_type=clean_text(get_value(row, mapping, "fuel_type")),
        efficiency=to_number(get_value(row, mapping, "efficiency")),
        fuel_prices=fuel_prices,
    )
    if expected_vehicle is None:
        if should_pay_vehicle(is_outside or "관외" in trip_type, is_outside_external, is_private_car, is_leave, is_external_only):
            findings.append(Finding(row_index, "vehicle_cost", WARN, "차량운행비 계산을 위한 거리/유가/연비 확인 필요"))
    else:
        compare_money(findings, row_index, row, mapping, "vehicle_cost", expected_vehicle, "차량운행비가 규정 계산액과 다릅니다")

    validate_efficiency_type(findings, row_index, row, mapping)
    return findings


def check_time_boundaries(
    findings: list[Finding],
    row_index: int,
    request_start: datetime | None,
    request_end: datetime | None,
    actual_out: time | None,
    actual_return: time | None,
    work_start: time | None,
    work_end: time | None,
) -> None:
    if request_start and actual_out:
        early_allowed = work_start and request_start.time() == work_start
        if actual_out < request_start.time() and not early_allowed:
            findings.append(Finding(row_index, "actual_out", ERROR, "실제 외출시간이 출장 신청 시작시간보다 빠릅니다"))
    if request_end and actual_return:
        late_allowed = work_end and request_end.time() == work_end
        if actual_return > request_end.time() and not late_allowed:
            findings.append(Finding(row_index, "actual_return", ERROR, "실제 복귀시간이 출장 신청 종료시간보다 늦습니다"))


def expected_daily_allowance(
    is_outside: bool,
    official_car: bool,
    request_start: datetime | None,
    request_end: datetime | None,
    actual_out: time | None,
    actual_return: time | None,
    use_actual_time: bool,
) -> int:
    base = DAILY_ALLOWANCE_OUT_CITY if is_outside else DAILY_ALLOWANCE_IN_CITY
    start, end = effective_time_range(request_start, request_end, actual_out, actual_return, use_actual_time)
    hours = elapsed_hours(start, end)
    if not is_outside and official_car and hours is not None and hours < 4:
        return 0
    if official_car:
        return int(base * 0.5)
    return base


def expected_meal_allowance(
    request_start: datetime | None,
    request_end: datetime | None,
    actual_out: time | None,
    actual_return: time | None,
    use_actual_time: bool,
    excluded_meals: set[str],
) -> int:
    start, end = effective_time_range(request_start, request_end, actual_out, actual_return, use_actual_time)
    if not start or not end:
        return 0
    count = 0
    for meal, (meal_start, meal_end) in MEAL_WINDOWS.items():
        if meal in excluded_meals:
            continue
        if start <= meal_start and end >= meal_end:
            count += 1
    return count * MEAL_ALLOWANCE


def expected_vehicle_cost(
    is_outside: bool,
    is_outside_external: bool,
    is_private_car: bool,
    is_leave: bool,
    is_external_only: bool,
    distance: float | None,
    fuel_type: str,
    efficiency: float | None,
    fuel_prices: dict[str, float],
) -> int | None:
    if not should_pay_vehicle(is_outside, is_outside_external, is_private_car, is_leave, is_external_only):
        return 0
    fuel_price = fuel_prices.get(fuel_type)
    efficiency = efficiency or DEFAULT_EFFICIENCY.get(fuel_type)
    if distance is None or fuel_price is None or efficiency is None or efficiency == 0:
        return None
    return int(round(distance * fuel_price / efficiency, -1))


def should_pay_vehicle(
    is_outside: bool,
    is_outside_external: bool,
    is_private_car: bool,
    is_leave: bool,
    is_external_only: bool,
) -> bool:
    return (is_outside or is_outside_external) and is_private_car and not is_leave and not is_external_only


def validate_efficiency_type(findings: list[Finding], row_index: int, row: pd.Series, mapping: dict[str, str | None]) -> None:
    fuel_type = clean_text(get_value(row, mapping, "fuel_type"))
    current = clean_text(get_value(row, mapping, "efficiency_type"))
    expected = FUEL_EFFICIENCY_LABELS.get(fuel_type)
    if expected and current and current != expected:
        findings.append(Finding(row_index, "efficiency_type", WARN, f"유종구분에 따른 연비구분은 {expected}입니다", expected, current))
    if expected and not current:
        findings.append(Finding(row_index, "efficiency_type", WARN, f"연비구분 입력누락: {expected} 표시 필요", expected, current))


def compare_money(
    findings: list[Finding],
    row_index: int,
    row: pd.Series,
    mapping: dict[str, str | None],
    field: str,
    expected: int,
    message: str,
) -> None:
    actual = to_number(get_value(row, mapping, field))
    if actual is None:
        findings.append(Finding(row_index, field, ERROR, f"{display_field(field)} 입력누락", expected, actual))
        return
    if int(round(actual)) != int(expected):
        findings.append(Finding(row_index, field, ERROR, f"{message} (기대값 {expected:,}원, 입력값 {int(actual):,}원)", expected, actual))


def assert_zero(
    findings: list[Finding],
    row_index: int,
    row: pd.Series,
    mapping: dict[str, str | None],
    field: str,
    message: str,
) -> None:
    actual = to_number(get_value(row, mapping, field))
    if actual not in (None, 0):
        findings.append(Finding(row_index, field, ERROR, f"{message} (0원이어야 함)", 0, actual))


def merge_attendance(
    row: pd.Series,
    attendance_df: pd.DataFrame | None,
    travel_mapping: dict[str, str | None],
    attendance_mapping: dict[str, str | None],
) -> dict[str, Any]:
    if attendance_df is None or attendance_df.empty:
        return {}
    employee = clean_text(get_value(row, travel_mapping, "employee"))
    trip_date = to_date(get_value(row, travel_mapping, "trip_date") or get_value(row, travel_mapping, "request_start"))
    candidates = attendance_df
    emp_col = attendance_mapping.get("employee")
    date_col = attendance_mapping.get("trip_date")
    if employee and emp_col in attendance_df.columns:
        candidates = candidates[candidates[emp_col].astype(str).str.strip() == employee]
    if trip_date and date_col in candidates.columns:
        dates = candidates[date_col].apply(to_date)
        candidates = candidates[dates == trip_date]
    if candidates.empty:
        return {}
    matched = candidates.iloc[0]
    return {
        "actual_out": get_value(matched, attendance_mapping, "actual_out"),
        "actual_return": get_value(matched, attendance_mapping, "actual_return"),
        "work_start": get_value(matched, attendance_mapping, "work_start"),
        "work_end": get_value(matched, attendance_mapping, "work_end"),
    }


def apply_findings_to_workbook(
    original_excel: Any,
    output_df: pd.DataFrame,
    findings: list[Finding],
    mapping: dict[str, str | None],
    sheet_name: str | int | None = None,
) -> BytesIO:
    original_excel.seek(0)
    try:
        workbook = load_workbook(original_excel)
        if isinstance(sheet_name, str) and sheet_name in workbook.sheetnames:
            worksheet = workbook[sheet_name]
        else:
            worksheet = workbook.active
    except Exception:
        workbook = Workbook()
        worksheet = workbook.active
        for row in dataframe_to_rows(output_df, index=False, header=True):
            worksheet.append(row)

    existing_headers = [cell.value for cell in worksheet[1]]
    header_to_col = {str(value): idx + 1 for idx, value in enumerate(existing_headers) if value is not None}

    for output_col in ["검증상태", "오류사유"]:
        if output_col not in header_to_col:
            worksheet.cell(row=1, column=worksheet.max_column + 1, value=output_col)
            header_to_col[output_col] = worksheet.max_column

    for idx, result_row in output_df.iterrows():
        excel_row = idx + 2
        for column_name, value in result_row.items():
            if column_name in header_to_col:
                worksheet.cell(excel_row, header_to_col[column_name], value)
        worksheet.cell(excel_row, header_to_col["검증상태"], result_row["검증상태"])
        worksheet.cell(excel_row, header_to_col["오류사유"], result_row["오류사유"])

    for finding in findings:
        column_name = mapping.get(finding.field)
        if column_name and column_name in header_to_col:
            cell = worksheet.cell(row=finding.row_index + 2, column=header_to_col[column_name])
        else:
            cell = worksheet.cell(row=finding.row_index + 2, column=header_to_col["오류사유"])
        cell.fill = ERROR_FILL if finding.severity == ERROR else WARN_FILL

    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer


def summarize_findings(output_df: pd.DataFrame, findings: list[Finding]) -> tuple[pd.DataFrame, dict[str, int]]:
    if findings:
        summary_df = pd.DataFrame(
            [
                {
                    "행번호": finding.row_index + 2,
                    "심각도": finding.severity,
                    "항목": display_field(finding.field),
                    "사유": finding.message,
                    "기대값": finding.expected,
                    "입력값": finding.actual,
                }
                for finding in findings
            ]
        )
    else:
        summary_df = pd.DataFrame(columns=["행번호", "심각도", "항목", "사유", "기대값", "입력값"])
    counts = output_df["검증상태"].value_counts().to_dict() if "검증상태" in output_df else {}
    return summary_df, {OK: counts.get(OK, 0), WARN: counts.get(WARN, 0), ERROR: counts.get(ERROR, 0)}


def effective_time_range(
    request_start: datetime | None,
    request_end: datetime | None,
    actual_out: time | None,
    actual_return: time | None,
    use_actual_time: bool,
) -> tuple[time | None, time | None]:
    if use_actual_time and actual_out and actual_return:
        return actual_out, actual_return
    return (request_start.time() if request_start else None, request_end.time() if request_end else None)


def elapsed_hours(start: time | None, end: time | None) -> float | None:
    if not start or not end:
        return None
    start_minutes = start.hour * 60 + start.minute
    end_minutes = end.hour * 60 + end.minute
    if end_minutes < start_minutes:
        end_minutes += 24 * 60
    return (end_minutes - start_minutes) / 60


def resolve_actual_time(value: Any, report_times: list[time], first: bool) -> time | None:
    if isinstance(value, str) and "복명보고" in value:
        if not report_times:
            return None
        return report_times[0] if first else report_times[-1]
    return to_time(value)


def parse_meal_flags(value: Any) -> set[str]:
    text = clean_text(value)
    if not text:
        return set()
    result = {meal for meal in MEAL_WINDOWS if meal in text}
    if "아침" in text:
        result.add("조식")
    if "점심" in text:
        result.add("중식")
    if "저녁" in text:
        result.add("석식")
    if text in {"Y", "YES", "1", "TRUE", "O", "○", "있음"}:
        return set(MEAL_WINDOWS)
    return result


def normalize_pdf_text(text: str) -> str:
    text = text.replace("\u00a0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{2,}", "\n", text)
    return text.strip()


def extract_section_trip_type(block: str) -> str:
    compact = re.sub(r"\s+", "", block)
    if "국내출장관외" in compact:
        base = "관외"
    elif "국내출장관내" in compact:
        base = "관내"
    else:
        base = ""
    if "외부강의" in compact and base:
        return f"{base}I외부강의"
    if "외부강의" in compact:
        return "외부강의"
    return base


def parse_request_row_from_lines(lines: list[str], date_idx: int, section_type: str) -> dict[str, Any]:
    start_date = parse_date_from_line(lines[date_idx])
    end_date = parse_date_from_line(lines[date_idx + 1]) if date_idx + 1 < len(lines) else start_date
    if not start_date:
        return {}

    next_date_idx = next(
        (idx for idx in range(date_idx + 1, len(lines)) if re.search(r"\d{4}[.\-/]\d{1,2}[.\-/]\d{1,2}\s*~", lines[idx])),
        len(lines),
    )
    row_tail = lines[date_idx + 2 : next_date_idx]
    time_idx = next((idx for idx, line in enumerate(row_tail) if parse_time_range(line)), None)
    if time_idx is None:
        return {}

    start_time, end_time = parse_time_range(row_tail[time_idx])
    transport_lines = row_tail[:time_idx]
    transport_idx = find_transport_line_index(transport_lines)
    if transport_idx is None:
        destination_lines = transport_lines
        transport = infer_transport(" ".join(row_tail))
    else:
        destination_lines = transport_lines[:transport_idx]
        transport = infer_transport(" ".join(transport_lines[transport_idx:]))

    employee = extract_employee_before_date(lines, date_idx)
    destination = clean_joined_lines(destination_lines)
    if not destination:
        destination = first_match("\n".join(lines), [r"(?:출장지 및 지역|출장지|목적지)\s*[:：]?\s*([^\n\r]{2,80})"])

    row = {
        "employee": employee,
        "trip_type": section_type or infer_trip_type(" ".join(lines), destination),
        "destination": trim_label_noise(destination),
        "transport": transport,
        "request_start": datetime.combine(start_date, start_time),
        "request_end": datetime.combine(end_date or start_date, end_time),
        "trip_date": start_date,
    }
    return {field: value for field, value in row.items() if not is_blank(value)}


def parse_date_from_line(line: str) -> date | None:
    match = re.search(r"(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})", line)
    if not match:
        return None
    year, month, day = match.groups()
    try:
        return date(int(year), int(month), int(day))
    except ValueError:
        return None


def parse_time_range(line: str) -> tuple[time, time] | None:
    match = re.search(r"([01]?\d|2[0-3])[:시]\s*([0-5]\d)\s*~\s*([01]?\d|2[0-3])[:시]\s*([0-5]\d)", line)
    if not match:
        return None
    start_hour, start_minute, end_hour, end_minute = match.groups()
    return time(int(start_hour), int(start_minute)), time(int(end_hour), int(end_minute))


def find_transport_line_index(lines: list[str]) -> int | None:
    for idx, line in enumerate(lines):
        if infer_transport(line):
            return idx
    return None


def extract_employee_before_date(lines: list[str], date_idx: int) -> str:
    position_words = ["책임연구원", "선임연구원", "주임연구원", "연구원", "실장", "팀장", "매니저", "사원", "대표이사"]
    for idx in range(date_idx - 1, -1, -1):
        if lines[idx] in position_words and idx + 1 < date_idx:
            candidate = lines[idx + 1].strip()
            if re.fullmatch(r"[가-힣]{2,5}", candidate):
                return candidate
    for idx in range(date_idx - 1, max(-1, date_idx - 8), -1):
        candidate = lines[idx].strip()
        if re.fullmatch(r"[가-힣]{2,5}", candidate) and candidate not in {"성명", "출장목적", "기간", "비고"}:
            return candidate
    return ""


def clean_joined_lines(lines: list[str]) -> str:
    filtered = [
        line
        for line in lines
        if line not in {"~", "비고", "기간", "출장지 및 지역"}
        and not re.fullmatch(r"~\s*", line)
        and not infer_transport(line)
    ]
    text = " ".join(filtered)
    text = re.sub(r"\s+", " ", text)
    return text.strip(" ,")


def first_match(text: str, patterns: list[str]) -> str:
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return ""


def tidy_pdf_value(value: Any) -> Any:
    if isinstance(value, str):
        value = re.split(r"\s{2,}|(?:\s(?:성명|출장자|신청자|출장지|목적지|행선지|교통수단|출장구분)\s*[:：])", value)[0]
        return value.strip(" -_/|,，")
    return value


def trim_label_noise(value: str) -> str:
    return re.split(r"\s(?:기간|일시|목적|용무|교통|동행|비고)\s*[:：]?", value)[0].strip()


def infer_trip_type(text: str, destination: str) -> str:
    if "휴가" in text:
        return "휴가"
    has_external = "외부강의" in text
    is_outside = bool(destination) and "청주" not in destination
    if has_external and is_outside:
        return "관외I외부강의"
    if has_external:
        return "관내I외부강의"
    return "관외" if is_outside else "관내"


def infer_transport(text: str) -> str:
    for keyword in ["자차", "자가", "개인차량", "관용차", "공용차량", "버스", "택시", "철도", "KTX", "기차"]:
        if keyword.lower() in text.lower():
            if keyword in {"자가", "개인차량"}:
                return "자차"
            if keyword == "공용차량":
                return "관용차"
            return keyword
    return ""


def extract_trip_datetimes(text: str) -> tuple[datetime | None, datetime | None]:
    full_matches = re.findall(
        r"(\d{4})[.\-/년]\s*(\d{1,2})[.\-/월]\s*(\d{1,2})일?\s*"
        r"([01]?\d|2[0-3])[:시]\s*([0-5]\d)?",
        text,
    )
    datetimes = [
        make_datetime(year, month, day, hour, minute or "00")
        for year, month, day, hour, minute in full_matches
    ]
    if len(datetimes) >= 2:
        return datetimes[0], datetimes[1]

    date_match = re.search(r"(\d{4})[.\-/년]\s*(\d{1,2})[.\-/월]\s*(\d{1,2})일?", text)
    time_matches = re.findall(r"(?<!\d)([01]?\d|2[0-3])[:시]\s*([0-5]\d)", text)
    if date_match and len(time_matches) >= 2:
        year, month, day = date_match.groups()
        start_hour, start_minute = time_matches[0]
        end_hour, end_minute = time_matches[1]
        return (
            make_datetime(year, month, day, start_hour, start_minute),
            make_datetime(year, month, day, end_hour, end_minute),
        )

    compact = re.search(
        r"(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2}).{0,20}?"
        r"([01]?\d|2[0-3])[:시]\s*([0-5]\d).{0,20}?"
        r"([01]?\d|2[0-3])[:시]\s*([0-5]\d)",
        text,
        flags=re.DOTALL,
    )
    if compact:
        year, month, day, start_hour, start_minute, end_hour, end_minute = compact.groups()
        return (
            make_datetime(year, month, day, start_hour, start_minute),
            make_datetime(year, month, day, end_hour, end_minute),
        )
    return None, None


def make_datetime(year: str, month: str, day: str, hour: str, minute: str) -> datetime | None:
    try:
        return datetime(int(year), int(month), int(day), int(hour), int(minute))
    except ValueError:
        return None


def get_value(row: pd.Series, mapping: dict[str, str | None], field: str) -> Any:
    column = mapping.get(field)
    if column and column in row.index:
        return row[column]
    return None


def to_number(value: Any) -> float | None:
    if is_blank(value):
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if math.isnan(value):
            return None
        return float(value)
    text = re.sub(r"[^0-9.\-]", "", str(value))
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def to_datetime(value: Any, row: pd.Series | None = None, mapping: dict[str, str | None] | None = None) -> datetime | None:
    if is_blank(value):
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    if isinstance(value, time):
        base_date = None
        if row is not None and mapping is not None:
            base_date = to_date(get_value(row, mapping, "trip_date"))
        return datetime.combine(base_date or date.today(), value)
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        return None
    return parsed.to_pydatetime()


def to_time(value: Any) -> time | None:
    if is_blank(value):
        return None
    if isinstance(value, datetime):
        return value.time().replace(second=0, microsecond=0)
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime().time().replace(second=0, microsecond=0)
    if isinstance(value, time):
        return value.replace(second=0, microsecond=0)
    if isinstance(value, (int, float)) and 0 <= value < 1:
        minutes = int(round(value * 24 * 60))
        return time(minutes // 60, minutes % 60)
    match = re.search(r"([01]?\d|2[0-3])[:시]\s*([0-5]\d)", str(value))
    if match:
        return time(int(match.group(1)), int(match.group(2)))
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        return None
    return parsed.to_pydatetime().time().replace(second=0, microsecond=0)


def to_date(value: Any) -> date | None:
    parsed = to_datetime(value)
    if parsed:
        return parsed.date()
    return None


def clean_text(value: Any) -> str:
    if is_blank(value):
        return ""
    return str(value).strip()


def is_blank(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    return str(value).strip() == ""


def yes(value: Any) -> bool:
    return clean_text(value).upper() in {"Y", "YES", "TRUE", "1", "O", "○", "사용", "사용함", "해당"}


def display_field(field: str) -> str:
    labels = {
        "employee": "성명",
        "trip_date": "출장일",
        "trip_type": "출장구분",
        "destination": "목적지",
        "transport": "교통수단",
        "official_car": "관용차사용",
        "vehicle_cost": "차량운행비",
        "daily_allowance": "일비",
        "meal_allowance": "식비",
        "distance": "거리",
        "fuel_type": "유종구분",
        "fuel_price": "유가",
        "efficiency_type": "연비구분",
        "efficiency": "연비/전비",
        "request_start": "신청 시작시간",
        "request_end": "신청 종료시간",
        "actual_out": "실제 외출시간",
        "actual_return": "실제 복귀시간",
        "work_start": "근무 시작시간",
        "work_end": "근무 종료시간",
    }
    return labels.get(field, field)
