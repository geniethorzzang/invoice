# -*- coding: utf-8 -*-
"""
무역 상업 인보이스(Commercial Invoice) 초안 자동 생성 프로그램
- CSV/XLSX 파일 읽기, 헤더 동적 인식, Word(.docx) 출력
"""

import os
from pathlib import Path
from typing import Optional

import pandas as pd
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


# ----- 1. 데이터 파일 읽기 (CSV 및 XLSX 동시 지원) -----

def read_data(file_path: str, header_row: int = 0, encoding: Optional[str] = None) -> pd.DataFrame:
    """
    파일 확장자에 따라 pandas로 CSV 또는 XLSX를 읽어 데이터프레임으로 반환.
    첫 번째 행(또는 header_row)을 헤더로 사용.

    :param file_path: 데이터 파일 경로
    :param header_row: 헤더로 사용할 행 인덱스 (0이면 첫 번째 행)
    :param encoding: CSV 읽을 때 사용할 인코딩 (None이면 utf-8, 실패 시 cp949 시도)
    :return: DataFrame
    """
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"파일을 찾을 수 없습니다: {file_path}")

    suffix = path.suffix.lower()
    if suffix == ".csv":
        encodings = [encoding or "utf-8", "cp949", "euc-kr"]
        last_error: Optional[Exception] = None
        for enc in encodings:
            try:
                return pd.read_csv(file_path, header=header_row, encoding=enc)
            except UnicodeDecodeError as e:
                last_error = e
                continue
        if last_error:
            raise last_error
        return pd.read_csv(file_path, header=header_row, encoding=encodings[0])
    elif suffix in (".xlsx", ".xls"):
        return pd.read_excel(file_path, header=header_row, engine="openpyxl")
    else:
        raise ValueError(f"지원하지 않는 확장자입니다: {suffix}. .csv 또는 .xlsx를 사용하세요.")


def get_headers(df: pd.DataFrame) -> list[str]:
    """데이터프레임의 헤더(컬럼명)를 리스트로 추출."""
    return list(df.columns)


def row_to_dict(row: pd.Series, headers: list[str]) -> dict[str, str]:
    """한 행을 헤더 이름을 키로 하는 딕셔너리로 변환. 값은 문자열로 통일."""
    return {h: _to_str(row.get(h, "")) for h in headers}


def _to_str(val: object) -> str:
    """값을 문자열로 변환. NaN/NaT는 빈 문자열."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    if hasattr(val, "strftime"):
        return val.strftime("%Y-%m-%d")
    return str(val).strip()


# ----- 2. 필수 포함 항목 동적 추출 및 매핑 -----

def find_matching_header(candidates: list[str], file_headers: list[str]) -> Optional[str]:
    """후보 이름 중 파일 헤더에 존재하는 첫 번째 항목 반환 (대소문자 무시)."""
    file_set = {h.strip().lower(): h for h in file_headers}
    for c in candidates:
        if c.strip().lower() in file_set:
            return file_set[c.strip().lower()]
    return None


# 양식 필드별 매핑 후보 (템플릿 레이아웃 순서)
# 좌측: SHIPPER, CONSIGNEE, NOTIFY PARTY / 우측: Invoice No.&date, Other Reference and Remark
# 중간: Port of Loading, Port of Discharge, Vessel/Flight, Sailing on or about, Terms of delivery and payment
INFO_FIELD_CANDIDATES: list[tuple[str, list[str]]] = [
    ("Invoice No.", ["Invoice No.", "Invoice No", "인보이스번호", "invoice_no"]),
    ("발행일", ["발행일", "Date", "날짜", "date"]),
    ("Shipper(수출자)", ["Shipper(수출자)", "Shipper", "수출자", "shipper"]),
    ("Consignee(수입자)", ["Consignee(수입자)", "Consignee", "수입자", "consignee"]),
    ("Notify Party", ["Notify Party", "NOTIFY PARTY", "통지처", "notify_party"]),
    ("Other Reference", ["Other Reference", "Remark", "담당자", "Contact", "비고"]),
    ("선적항", ["선적항", "Port of Loading", "POL", "port_of_loading"]),
    ("도착항", ["도착항", "Port of Discharge", "POD", "목적항"]),
    ("Vessel/Flight", ["Vessel/Flight", "Vessel", "Flight", "선박", "항공"]),
    ("Sailing on or about", ["Sailing on or about", "납기일", "Delivery", "납기", "sailing"]),
    ("결제조건", ["결제조건", "Payment", "payment", "결제 조건"]),
    ("Incoterms", ["Incoterms", "incoterms"]),
    ("원산지", ["원산지", "Origin", "origin"]),
    ("담당자", ["담당자", "Contact", "contact", "담당"]),
]

# 품목 테이블 5열: Marks & No. of PKGS | Description of Goods | Quantity | Unit price | Amount
TABLE_FIELD_CANDIDATES: list[list[str]] = [
    ["No", "No.", "Marks", "번호", "no", "Marks & No. of PKGS"],
    ["품목명", "Description", "품목", "description", "품명"],
    ["HS코드", "HS Code", "HS code", "hs코드", "HS코드"],
    ["수량(EA)", "수량", "Quantity", "Qty", "quantity", "qty"],
    ["단가(USD)", "단가", "Unit Price", "단가(USD)", "unit_price", "Unit Price (USD)"],
    ["금액(USD)", "금액", "Amount", "금액(USD)", "amount", "Amount (USD)"],
]


def build_info_mapping(row_dict: dict[str, str], file_headers: list[str]) -> list[tuple[str, str]]:
    """
    상단 정보 블록용 (레이블, 값) 리스트 생성.
    파일 헤더와 후보를 매칭하여 실제 존재하는 필드만 순서대로 반환.
    """
    result: list[tuple[str, str]] = []
    for label, candidates in INFO_FIELD_CANDIDATES:
        key = find_matching_header(candidates, file_headers)
        if key is not None:
            result.append((label, row_dict.get(key, "")))
    return result


def _get_value_by_candidates(
    row_dict: dict[str, str], file_headers: list[str], candidates: list[str]
) -> str:
    """후보 컬럼명 중 매칭되는 첫 번째 키로 row_dict에서 값 반환."""
    key = find_matching_header(candidates, file_headers)
    return row_dict.get(key, "") if key else ""


def build_template_data(
    row_dict: dict[str, str], file_headers: list[str]
) -> dict[str, str | list[list[str]]]:
    """
    양식 레이아웃용 데이터 딕셔너리 생성.
    - 헤더 좌/우 블록, 중간 선박/조건, 품목 테이블 5열(Marks, Description, Quantity, Unit price, Amount), TOTAL.
    """
    info = build_info_mapping(row_dict, file_headers)
    info_map = {label: value for label, value in info}

    # 테이블 5열: Marks & No. | Description of Goods | Quantity | Unit price | Amount
    marks = _get_value_by_candidates(row_dict, file_headers, TABLE_FIELD_CANDIDATES[0])
    desc = _get_value_by_candidates(row_dict, file_headers, TABLE_FIELD_CANDIDATES[1])
    hs = _get_value_by_candidates(row_dict, file_headers, TABLE_FIELD_CANDIDATES[2])
    description_of_goods = f"{desc}".strip()
    if hs:
        description_of_goods = f"{description_of_goods} (HS: {hs})".strip() if description_of_goods else f"HS: {hs}"
    qty = _get_value_by_candidates(row_dict, file_headers, TABLE_FIELD_CANDIDATES[3])
    unit_price = _get_value_by_candidates(row_dict, file_headers, TABLE_FIELD_CANDIDATES[4])
    amount = _get_value_by_candidates(row_dict, file_headers, TABLE_FIELD_CANDIDATES[5])

    total_amount = amount  # 1행 기준; 여러 행이면 합산 가능

    return {
        "invoice_no": info_map.get("Invoice No.", ""),
        "date": info_map.get("발행일", ""),
        "shipper": info_map.get("Shipper(수출자)", ""),
        "consignee": info_map.get("Consignee(수입자)", ""),
        "notify_party": info_map.get("Notify Party", ""),
        "other_reference_remark": info_map.get("Other Reference", ""),
        "port_of_loading": info_map.get("선적항", ""),
        "port_of_discharge": info_map.get("도착항", ""),
        "vessel_flight": info_map.get("Vessel/Flight", ""),
        "sailing_on_or_about": info_map.get("Sailing on or about", ""),
        "terms_delivery_payment": " / ".join(
            list(filter(None, [info_map.get("Incoterms", ""), info_map.get("결제조건", "")]))
        ),
        "table_rows": [[marks, description_of_goods, qty, unit_price, amount]],
        "total_amount": total_amount,
    }


def build_table_columns_and_rows(
    row_dict: dict[str, str], file_headers: list[str]
) -> tuple[list[str], list[list[str]]]:
    """
    품목 테이블용 컬럼명 리스트와, 해당 행 1건을 셀 값 리스트로 반환.
    반환: (컬럼명_리스트, [행_데이터_리스트])
    """
    columns: list[str] = []
    for candidates in TABLE_FIELD_CANDIDATES:
        key = find_matching_header(candidates, file_headers)
        if key is not None:
            columns.append(key)
    row_values = [row_dict.get(col, "") for col in columns]
    return columns, [row_values]


# ----- 3. 수정 가능한 Word 문서(.docx) 출력 (양식 레이아웃) -----

def _set_cell_font(cell, font_size: int = 9, bold: bool = False) -> None:
    """셀 내 문단/런에 맑은고딕 및 크기 적용."""
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(font_size)
            run.font.name = "Malgun Gothic"
            run.bold = bold
            if run._element.rPr is not None and run._element.rPr.rFonts is not None:
                run._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")


def _add_cell_text(cell, label: str, value: str, bold_label: bool = True) -> None:
    """셀에 레이블(굵게) + 값 추가 후 폰트 적용."""
    cell.paragraphs[0].clear()
    p = cell.paragraphs[0]
    r1 = p.add_run(label + "\n")
    r1.bold = bold_label
    r2 = p.add_run(value)
    for run in p.runs:
        run.font.size = Pt(9)
        run.font.name = "Malgun Gothic"
        if run._element.rPr is not None:
            rFonts = run._element.rPr.rFonts
            if rFonts is not None:
                rFonts.set(qn("w:eastAsia"), "Malgun Gothic")


def create_invoice_document_from_template(
    template_data: dict[str, str | list[list[str]]], output_path: str
) -> None:
    """
    양식 이미지와 동일한 레이아웃: COMMERCIAL INVOICE 제목, 좌(SHIPPER/CONSIGNEE/NOTIFY PARTY),
    우(Invoice No.&date, Other Reference and Remark), 중간(Port of Loading/Discharge, Vessel, Sailing, Terms),
    품목 테이블 5열, TOTAL, Yours faithfully.
    """
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(1.25)
    section.bottom_margin = Cm(1.25)
    section.left_margin = Cm(1.25)
    section.right_margin = Cm(1.25)

    # ----- 제목: COMMERCIAL INVOICE (가운데, 굵게, 큰 글씨) -----
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("COMMERCIAL INVOICE")
    run.bold = True
    run.font.size = Pt(18)
    run.font.name = "Arial"
    doc.add_paragraph()

    # ----- Section 1: 헤더 (좌: SHIPPER / CONSIGNEE / NOTIFY PARTY | 우: Invoice No.&date / Other Reference and Remark) -----
    header_table = doc.add_table(rows=3, cols=2)
    header_table.autofit = False
    header_table.columns[0].width = Cm(8.5)
    header_table.columns[1].width = Cm(8.5)

    # 좌측 열: SHIPPER, CONSIGNEE, NOTIFY PARTY (각 셀에 레이블 소문자+굵게, 상단 왼쪽)
    labels_left = ["SHIPPER:", "CONSIGNEE:", "NOTIFY PARTY:"]
    values_left = [
        str(template_data.get("shipper", "")),
        str(template_data.get("consignee", "")),
        str(template_data.get("notify_party", "")),
    ]
    for r in range(3):
        cell = header_table.rows[r].cells[0]
        _add_cell_text(cell, labels_left[r], values_left[r], bold_label=True)

    # 우측 열 상단: Invoice No. and date
    cell_inv = header_table.rows[0].cells[1]
    cell_inv.paragraphs[0].clear()
    p = cell_inv.paragraphs[0]
    p.add_run("Invoice No. and date:\n").bold = True
    p.add_run(f"{template_data.get('invoice_no', '')}  {template_data.get('date', '')}")
    _set_cell_font(cell_inv, 9, False)

    # 우측 열 2~3행: Other Reference and Remark (Consignee + Notify Party 높이에 맞춤)
    cell_ref = header_table.rows[1].cells[1]
    header_table.rows[1].cells[1].merge(header_table.rows[2].cells[1])
    cell_ref.paragraphs[0].clear()
    p = cell_ref.paragraphs[0]
    p.add_run("Other Reference and Remark:\n").bold = True
    p.add_run(str(template_data.get("other_reference_remark", "")))
    _set_cell_font(cell_ref, 9, False)

    doc.add_paragraph()

    # ----- Section 2: Logistics and Terms (Port of Loading | Port of Discharge / Vessel | Sailing / Terms) -----
    mid_table = doc.add_table(rows=2, cols=3)
    mid_table.autofit = False
    mid_table.columns[0].width = Cm(4)
    mid_table.columns[1].width = Cm(4)
    mid_table.columns[2].width = Cm(8)

    mid_table.rows[0].cells[0].text = "Port of Loading:\n" + str(template_data.get("port_of_loading", ""))
    mid_table.rows[0].cells[1].text = "Port of Discharge:\n" + str(template_data.get("port_of_discharge", ""))
    mid_table.rows[1].cells[0].text = "Vessel/Flight:\n" + str(template_data.get("vessel_flight", ""))
    mid_table.rows[1].cells[1].text = "Sailing on or about:\n" + str(template_data.get("sailing_on_or_about", ""))
    # Terms of delivery and payment (2행 합침)
    cell_terms = mid_table.rows[0].cells[2]
    mid_table.rows[0].cells[2].merge(mid_table.rows[1].cells[2])
    cell_terms.paragraphs[0].clear()
    p = cell_terms.paragraphs[0]
    p.add_run("Terms of delivery and payment:\n").bold = True
    p.add_run(str(template_data.get("terms_delivery_payment", "")))
    for c in range(3):
        for r in range(2):
            _set_cell_font(mid_table.rows[r].cells[c], 9, False)

    doc.add_paragraph()

    # ----- Section 3: 품목 테이블 (Marks & No. of PKGS | Description of Goods | Quantity | Unit price | Amount) -----
    table_headers = ["Marks & No. of PKGS", "Description of Goods", "Quantity", "Unit price", "Amount"]
    rows_data: list[list[str]] = list(template_data.get("table_rows") or [])

    item_table = doc.add_table(rows=1 + len(rows_data) + 1, cols=5)  # 헤더 + 데이터 + TOTAL 행
    item_table.style = "Table Grid"
    item_table.autofit = False
    col_widths = [Cm(2.2), Cm(5), Cm(1.8), Cm(2), Cm(2.2)]
    for c in range(5):
        item_table.columns[c].width = col_widths[c]

    # 헤더 행 (굵게, 소문자 헤더 문구)
    for c, name in enumerate(table_headers):
        item_table.rows[0].cells[c].text = name
        _set_cell_font(item_table.rows[0].cells[c], 9, True)

    # 데이터 행
    for r, row_vals in enumerate(rows_data):
        for c in range(5):
            val = _to_str(row_vals[c]) if c < len(row_vals) else ""
            item_table.rows[r + 1].cells[c].text = val
            _set_cell_font(item_table.rows[r + 1].cells[c], 9, False)

    # TOTAL 행 (Description 셀에 "TOTAL", Amount 셀에 합계)
    total_row_idx = 1 + len(rows_data)
    item_table.rows[total_row_idx].cells[0].text = ""
    item_table.rows[total_row_idx].cells[1].text = ""
    item_table.rows[total_row_idx].cells[2].text = ""
    item_table.rows[total_row_idx].cells[3].text = "TOTAL"
    item_table.rows[total_row_idx].cells[4].text = str(template_data.get("total_amount", ""))
    _set_cell_font(item_table.rows[total_row_idx].cells[3], 9, True)
    _set_cell_font(item_table.rows[total_row_idx].cells[4], 9, False)

    doc.add_paragraph()
    doc.add_paragraph()

    # ----- 하단: 서명/스탬프 공간 + Yours faithfully -----
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Yours faithfully")
    run.italic = True
    run.font.size = Pt(11)
    run.font.name = "Malgun Gothic"
    if run._element.rPr is not None and run._element.rPr.rFonts is not None:
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")

    doc.save(output_path)


def create_invoice_document(
    info_pairs: list[tuple[str, str]],
    table_headers: list[str],
    table_rows: list[list[str]],
    output_path: str,
) -> None:
    """
    (기존 호환) template_data로 변환 후 양식 레이아웃으로 저장.
    """
    row_dict = dict(info_pairs)
    template_data = {
        "invoice_no": row_dict.get("Invoice No.", ""),
        "date": row_dict.get("발행일", ""),
        "shipper": row_dict.get("Shipper(수출자)", ""),
        "consignee": row_dict.get("Consignee(수입자)", ""),
        "notify_party": row_dict.get("Notify Party", ""),
        "other_reference_remark": row_dict.get("Other Reference", ""),
        "port_of_loading": row_dict.get("선적항", ""),
        "port_of_discharge": row_dict.get("도착항", ""),
        "vessel_flight": row_dict.get("Vessel/Flight", ""),
        "sailing_on_or_about": row_dict.get("Sailing on or about", ""),
        "terms_delivery_payment": " / ".join(
            filter(None, [row_dict.get("Incoterms", ""), row_dict.get("결제조건", "")])
        ),
        "table_rows": table_rows if len(table_headers) >= 5 else [[r[i] if i < len(r) else "" for i in range(5)] for r in table_rows],
        "total_amount": table_rows[0][-1] if table_rows and len(table_rows[0]) >= 5 else "",
    }
    create_invoice_document_from_template(template_data, output_path)


def generate_invoice_from_row(
    file_path: str,
    output_path: str,
    row_index: int = 0,
    header_row: int = 0,
) -> None:
    """
    데이터 파일에서 한 행을 읽어 양식 레이아웃으로 인보이스 Word 문서를 생성.

    :param file_path: CSV 또는 XLSX 경로
    :param output_path: 저장할 .docx 경로
    :param row_index: 사용할 데이터 행 인덱스 (0이면 첫 번째 행)
    :param header_row: 헤더로 사용할 행 인덱스 (엑셀에서 제목 행 다음이 헤더면 1)
    """
    df = read_data(file_path, header_row=header_row)
    headers = get_headers(df)

    if len(df) == 0:
        raise ValueError("데이터 행이 없습니다.")

    row = df.iloc[row_index]
    row_dict = row_to_dict(row, headers)
    template_data = build_template_data(row_dict, headers)
    create_invoice_document_from_template(template_data, output_path)


# ----- 4. 실행 가능한 메인 블록 -----

if __name__ == "__main__":
    # 사용할 데이터 파일 경로 (필요 시 수정)
    script_dir = os.path.dirname(os.path.abspath(__file__))
    try:
        data_file = input("데이터 파일 경로(.csv 또는 .xlsx, Enter=현재 폴더 자동 선택): ").strip()
    except (EOFError, UnicodeDecodeError):
        data_file = ""
    if not data_file:
        # 현재 폴더에서 첫 번째 xlsx 또는 csv 사용
        all_files = os.listdir(script_dir)
        xlsx_list = [f for f in all_files if f.lower().endswith(".xlsx") and not f.startswith("~")]
        csv_list = [f for f in all_files if f.lower().endswith(".csv")]
        if xlsx_list:
            data_file = os.path.join(script_dir, xlsx_list[0])
        elif csv_list:
            data_file = os.path.join(script_dir, csv_list[0])
        else:
            raise FileNotFoundError("데이터 파일을 지정하거나, 폴더에 .xlsx/.csv 파일을 넣어 두세요.")
    else:
        if not os.path.isabs(data_file):
            data_file = os.path.join(script_dir, data_file)

    # 헤더가 첫 번째 행이 아니면 (예: 엑셀에서 두 번째 행이 헤더) header_row=1 로 변경
    header_row = 0
    if data_file.lower().endswith(".xlsx"):
        # 엑셀에서 '제목 행 + 헤더' 구조인 경우 1로 설정
        header_row = 1

    # 출력 파일 경로 (한글 등 비ASCII가 있으면 기본 이름 사용)
    out_dir = os.path.dirname(os.path.abspath(data_file))
    base = os.path.splitext(os.path.basename(data_file))[0]
    try:
        base.encode("ascii")
        out_name = f"Commercial_Invoice_{base}.docx"
    except UnicodeEncodeError:
        out_name = "Commercial_Invoice_출력.docx"
    output_file = os.path.join(out_dir, out_name)

    generate_invoice_from_row(
        file_path=data_file,
        output_path=output_file,
        row_index=0,
        header_row=header_row,
    )
    print(f"인보이스가 생성되었습니다: {output_file}")
