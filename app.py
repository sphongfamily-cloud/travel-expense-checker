from __future__ import annotations

from typing import Any

import pandas as pd
import streamlit as st

from travel_validator import (
    FIELD_CANDIDATES,
    apply_trip_request_autofill,
    apply_trip_request_rows_autofill,
    apply_findings_to_workbook,
    build_fuel_price_map,
    detect_columns,
    extract_trip_request_data,
    extract_trip_request_rows,
    read_excel,
    read_pdf_text,
    summarize_findings,
    validate_travel_sheet,
)


st.set_page_config(page_title="여비검증 프로그램", page_icon="✅", layout="wide")


def main() -> None:
    st.title("여비검증 프로그램")
    st.caption("공직유관단체 출장 여비 지급명세서를 자동 검증하고 오류 셀을 표시한 엑셀 파일을 생성합니다.")

    with st.sidebar:
        st.header("파일 업로드")
        bulk_files = st.file_uploader(
            "한번에 업로드",
            type=["xlsx", "xlsm", "xls", "pdf", "png", "jpg", "jpeg", "webp"],
            accept_multiple_files=True,
            key="bulk_files",
            help="여비 엑셀, 근태 엑셀, 유가 엑셀, 출장신청서 PDF, 복명보고 PDF, 영수증 파일을 한 번에 선택하세요.",
        )
        classified = classify_bulk_files(bulk_files)

        with st.expander("개별 업로드", expanded=not bulk_files):
            travel_file = st.file_uploader("1. 여비지급명세서 엑셀", type=["xlsx", "xlsm", "xls"], key="travel")
            attendance_file = st.file_uploader("2. 캡스 근태기록 엑셀", type=["xlsx", "xlsm", "xls"], key="attendance")
            fuel_file = st.file_uploader("3. 유가 현황 엑셀", type=["xlsx", "xlsm", "xls"], key="fuel")
            request_pdfs = st.file_uploader("4. 출장신청서 PDF", type=["pdf"], accept_multiple_files=True, key="request_pdf")
            report_pdfs = st.file_uploader("5. 출장복명보고 PDF", type=["pdf"], accept_multiple_files=True, key="report_pdf")
            receipt_files = st.file_uploader(
                "6. 영수증 PDF 또는 이미지",
                type=["pdf", "png", "jpg", "jpeg", "webp"],
                accept_multiple_files=True,
                key="receipts",
            )

        travel_file = classified["travel_file"] or travel_file
        attendance_file = classified["attendance_file"] or attendance_file
        fuel_file = classified["fuel_file"] or fuel_file
        request_pdfs = classified["request_pdfs"] or request_pdfs
        report_pdfs = classified["report_pdfs"] or report_pdfs
        receipt_files = classified["receipt_files"] or receipt_files

        if bulk_files:
            st.success("업로드 파일을 자동 분류했습니다.")
            st.caption(format_classification(classified))

        template_file = st.file_uploader(
            "검증 결과를 반영할 원본 엑셀",
            type=["xlsx", "xlsm", "xls"],
            key="template_file",
            help="비워두면 여비지급명세서 엑셀에 결과를 반영합니다.",
        )

    if not travel_file:
        st.info("여비지급명세서 엑셀 파일을 업로드하면 검증을 시작할 수 있습니다.")
        return

    travel_sheet, attendance_sheet, fuel_sheet = pick_workbook_sheets(travel_file, attendance_file, fuel_file)

    if is_excel_file(travel_file):
        with st.expander("엑셀 시트 선택", expanded=False):
            if travel_sheet["sheets"]:
                travel_sheet["selected"] = st.selectbox("여비지급명세서 시트", travel_sheet["sheets"], index=travel_sheet["index"])
            if attendance_file and attendance_sheet["sheets"]:
                attendance_sheet["selected"] = st.selectbox("근태기록 시트", attendance_sheet["sheets"], index=attendance_sheet["index"])
            if fuel_file and fuel_sheet["sheets"]:
                fuel_sheet["selected"] = st.selectbox("유가현황 시트", fuel_sheet["sheets"], index=fuel_sheet["index"])

    travel_df = read_excel(travel_file, sheet_name=travel_sheet["selected"])
    attendance_df = read_excel(attendance_file, sheet_name=attendance_sheet["selected"]) if attendance_file else None
    fuel_df = read_excel(fuel_file, sheet_name=fuel_sheet["selected"]) if fuel_file else None

    if travel_file and attendance_file is None and fuel_file is None and travel_sheet["sheets"]:
        workbook_sheets = set(travel_sheet["sheets"])
        if any("캡스" in sheet or "근태" in sheet for sheet in workbook_sheets):
            attendance_sheet_name = choose_sheet(travel_sheet["sheets"], ["캡스 근태기록", "근태기록"])
            attendance_df = read_excel(travel_file, sheet_name=attendance_sheet_name) if attendance_sheet_name else None
        if any("유가" in sheet for sheet in workbook_sheets):
            fuel_sheet_name = choose_sheet(travel_sheet["sheets"], ["유가(휘발유", "유가"])
            fuel_df = read_excel(travel_file, sheet_name=fuel_sheet_name) if fuel_sheet_name else None

    if not travel_file:
        st.info("여비지급명세서 엑셀 파일을 업로드하면 검증을 시작할 수 있습니다.")
        return

    if bulk_files:
        st.subheader("한번에 업로드 분류 결과")
        st.dataframe(
            classification_rows(classified, travel_sheet["selected"], attendance_sheet["selected"], fuel_sheet["selected"]),
            use_container_width=True,
            hide_index=True,
        )

    st.subheader("컬럼 매핑")
    st.write("자동 탐지된 컬럼이 다르면 선택값을 수정하세요.")
    travel_mapping = mapping_editor("여비지급명세서", travel_df)
    attendance_mapping = mapping_editor("근태기록", attendance_df) if attendance_df is not None else {}
    fuel_mapping = mapping_editor("유가현황", fuel_df) if fuel_df is not None else {}

    request_text = read_pdf_text(request_pdfs)
    request_rows = extract_trip_request_rows(request_text)
    request_data = request_rows[0] if request_rows else extract_trip_request_data(request_text)
    autofill_enabled = False
    overwrite_enabled = False
    if request_pdfs:
        st.subheader("출장신청서 PDF 자동입력")
        if request_rows:
            st.caption(f"출장신청서에서 {len(request_rows):,}건을 추출했습니다. 여비지급명세서 행 순서대로 자동 입력합니다.")
            st.dataframe(
                [
                    {"순번": idx + 1, **{readable_field(field): value for field, value in row.items()}}
                    for idx, row in enumerate(request_rows)
                ],
                use_container_width=True,
                hide_index=True,
            )
            option_cols = st.columns(2)
            autofill_enabled = option_cols[0].checkbox("PDF 추출값으로 빈칸 자동 입력", value=True)
            overwrite_enabled = option_cols[1].checkbox("기존 입력값도 덮어쓰기", value=False)
        elif request_data:
            st.dataframe(
                [{"항목": readable_field(field), "추출값": value} for field, value in request_data.items()],
                use_container_width=True,
                hide_index=True,
            )
            option_cols = st.columns(2)
            autofill_enabled = option_cols[0].checkbox("PDF 추출값으로 빈칸 자동 입력", value=True)
            overwrite_enabled = option_cols[1].checkbox("기존 입력값도 덮어쓰기", value=False)
        else:
            st.warning("출장신청서 PDF에서 자동 입력할 항목을 찾지 못했습니다. 스캔 이미지 PDF라면 OCR 처리가 필요합니다.")

    col_a, col_b = st.columns([1, 3])
    with col_a:
        run = st.button("검증 실행", type="primary", use_container_width=True)
    with col_b:
        st.caption(f"지급명세서 {len(travel_df):,}건을 검증합니다.")

    if not run:
        st.dataframe(travel_df.head(20), use_container_width=True)
        return

    autofill_changes = None
    if autofill_enabled:
        if request_rows:
            travel_df, autofill_changes = apply_trip_request_rows_autofill(
                travel_df=travel_df,
                mapping=travel_mapping,
                request_rows=request_rows,
                overwrite=overwrite_enabled,
            )
        elif request_data:
            travel_df, autofill_changes = apply_trip_request_autofill(
                travel_df=travel_df,
                mapping=travel_mapping,
                request_data=request_data,
                overwrite=overwrite_enabled,
            )

    report_text = read_pdf_text(report_pdfs)
    receipt_text = read_pdf_text([file for file in receipt_files or [] if file.type == "application/pdf"])
    fuel_prices = build_fuel_price_map(fuel_df, fuel_mapping)

    output_df, findings = validate_travel_sheet(
        travel_df=travel_df,
        travel_mapping=travel_mapping,
        attendance_df=attendance_df,
        attendance_mapping=attendance_mapping,
        fuel_prices=fuel_prices,
        report_text="\n".join([request_text, report_text, receipt_text]),
    )
    summary_df, counts = summarize_findings(output_df, findings)
    output_excel = apply_findings_to_workbook(
        template_file or travel_file,
        output_df,
        findings,
        travel_mapping,
        sheet_name=travel_sheet["selected"],
    )

    if autofill_changes is not None:
        st.subheader("PDF 자동입력 반영 내역")
        if autofill_changes.empty:
            st.info("자동 입력할 빈 칸이 없습니다.")
        else:
            st.dataframe(autofill_changes, use_container_width=True, hide_index=True)

    st.subheader("검증 대시보드")
    metric_cols = st.columns(3)
    metric_cols[0].metric("정상", f"{counts['정상']:,}건")
    metric_cols[1].metric("주의", f"{counts['주의']:,}건")
    metric_cols[2].metric("오류", f"{counts['오류']:,}건")

    st.subheader("오류 사유 요약표")
    st.dataframe(summary_df, use_container_width=True, hide_index=True)

    st.subheader("검증 결과 미리보기")
    st.dataframe(output_df, use_container_width=True)

    st.download_button(
        label="검증 완료 엑셀 다운로드",
        data=output_excel,
        file_name="여비지급명세서_검증완료.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )


def mapping_editor(label: str, dataframe):
    detected = detect_columns(dataframe.columns)
    columns = ["선택 안 함", *[str(column) for column in dataframe.columns]]
    with st.expander(f"{label} 컬럼 매핑", expanded=label == "여비지급명세서"):
        mapping = {}
        fields = list(FIELD_CANDIDATES.keys())
        for idx in range(0, len(fields), 3):
            cols = st.columns(3)
            for field, col in zip(fields[idx : idx + 3], cols):
                detected_value = detected.get(field)
                default_index = columns.index(detected_value) if detected_value in columns else 0
                selected = col.selectbox(
                    readable_field(field),
                    columns,
                    index=default_index,
                    key=f"{label}-{field}",
                )
                mapping[field] = None if selected == "선택 안 함" else selected
    return mapping


def classify_bulk_files(files: list[Any] | None) -> dict[str, Any]:
    classified = {
        "travel_file": None,
        "attendance_file": None,
        "fuel_file": None,
        "request_pdfs": [],
        "report_pdfs": [],
        "receipt_files": [],
        "other_files": [],
    }
    for file in files or []:
        name = file.name.lower()
        ext = name.rsplit(".", 1)[-1] if "." in name else ""
        if ext in {"xlsx", "xlsm", "xls"}:
            if "근태" in name or "캡스" in name:
                classified["attendance_file"] = classified["attendance_file"] or file
            elif "유가" in name:
                classified["fuel_file"] = classified["fuel_file"] or file
            elif "여비" in name or "지급명세" in name:
                classified["travel_file"] = classified["travel_file"] or file
            else:
                classified["travel_file"] = classified["travel_file"] or file
        elif ext == "pdf":
            if "복명" in name or "보고" in name:
                classified["report_pdfs"].append(file)
            elif "영수" in name or "이용내역" in name or "카드" in name or "receipt" in name:
                classified["receipt_files"].append(file)
            elif "출장신청" in name or "신청서" in name:
                classified["request_pdfs"].append(file)
            else:
                classified["request_pdfs"].append(file)
        elif ext in {"png", "jpg", "jpeg", "webp"}:
            classified["receipt_files"].append(file)
        else:
            classified["other_files"].append(file)
    return classified


def format_classification(classified: dict[str, Any]) -> str:
    parts = []
    labels = {
        "travel_file": "여비",
        "attendance_file": "근태",
        "fuel_file": "유가",
        "request_pdfs": "출장신청서",
        "report_pdfs": "복명보고",
        "receipt_files": "영수증",
    }
    for key, label in labels.items():
        value = classified.get(key)
        if isinstance(value, list):
            parts.append(f"{label} {len(value)}개")
        elif value is not None:
            parts.append(f"{label} 1개")
    return " · ".join(parts)


def classification_rows(
    classified: dict[str, Any],
    travel_sheet: str | int | None,
    attendance_sheet: str | int | None,
    fuel_sheet: str | int | None,
) -> list[dict[str, str]]:
    rows = []
    scalar_items = [
        ("여비지급명세서", classified["travel_file"], travel_sheet),
        ("근태기록", classified["attendance_file"], attendance_sheet),
        ("유가현황", classified["fuel_file"], fuel_sheet),
    ]
    for category, file, sheet in scalar_items:
        if file:
            rows.append({"분류": category, "파일명": file.name, "시트": "" if sheet is None else str(sheet)})
    for category, key in [("출장신청서", "request_pdfs"), ("출장복명보고", "report_pdfs"), ("영수증", "receipt_files")]:
        for file in classified[key]:
            rows.append({"분류": category, "파일명": file.name, "시트": ""})
    return rows


def pick_workbook_sheets(travel_file: Any, attendance_file: Any | None, fuel_file: Any | None):
    travel_sheets = get_excel_sheets(travel_file)
    attendance_sheets = get_excel_sheets(attendance_file) if attendance_file else []
    fuel_sheets = get_excel_sheets(fuel_file) if fuel_file else []
    return (
        sheet_choice(travel_sheets, ["제출 1", "여비지급명세서", "여비"]),
        sheet_choice(attendance_sheets, ["제출 2", "캡스", "근태"]),
        sheet_choice(fuel_sheets, ["유가(휘발유", "제출 3", "유가"]),
    )


def sheet_choice(sheets: list[str], keywords: list[str]) -> dict[str, Any]:
    selected = choose_sheet(sheets, keywords)
    if selected is None and sheets:
        selected = sheets[0]
    index = sheets.index(selected) if selected in sheets else 0
    return {"sheets": sheets, "selected": selected if selected is not None else 0, "index": index}


def choose_sheet(sheets: list[str], keywords: list[str]) -> str | None:
    for keyword in keywords:
        for sheet in sheets:
            if keyword in sheet:
                return sheet
    return sheets[0] if sheets else None


def get_excel_sheets(file: Any | None) -> list[str]:
    if not file or not is_excel_file(file):
        return []
    if hasattr(file, "seek"):
        file.seek(0)
    try:
        excel = pd.ExcelFile(file)
        sheets = excel.sheet_names
    except Exception:
        sheets = []
    if hasattr(file, "seek"):
        file.seek(0)
    return sheets


def is_excel_file(file: Any | None) -> bool:
    return bool(file and str(getattr(file, "name", "")).lower().endswith((".xlsx", ".xlsm", ".xls")))


def readable_field(field: str) -> str:
    names = {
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
        "actual_out": "외출시간",
        "actual_return": "복귀시간",
        "work_start": "근무 시작시간",
        "work_end": "근무 종료시간",
        "meal_provided": "식사제공",
        "meeting_expense": "회의비사용",
        "status_note": "검증상태",
        "reason_note": "오류사유",
    }
    return names.get(field, field)


if __name__ == "__main__":
    main()
