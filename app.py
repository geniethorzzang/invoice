# -*- coding: utf-8 -*-
"""
Commercial Invoice 초안 생성 Streamlit 앱
- CSV/XLSX 업로드, 헤더 행 지정, 데이터 행 선택, Word(.docx) 다운로드
"""

import io
import os
import tempfile
from pathlib import Path

import streamlit as st
import pandas as pd

from invoice_generator import (
    read_data,
    get_headers,
    row_to_dict,
    build_template_data,
    create_invoice_document_from_template,
)

# 변경 이유: _str()를 호출 전에 정의해 NameError를 방지합니다.
def _str(val: object) -> str:
    """값을 문자열로 (NaN 등 처리)."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    if hasattr(val, "strftime"):
        return val.strftime("%Y-%m-%d")
    return str(val).strip()

# 페이지 설정
st.set_page_config(page_title="Commercial Invoice 생성", page_icon="📄", layout="wide")
st.title("📄 Commercial Invoice 초안 생성")

# 파일 업로드
uploaded = st.file_uploader(
    "데이터 파일을 선택하세요 (CSV 또는 XLSX)",
    type=["csv", "xlsx"],
    help="첫 행이 헤더인 CSV, 또는 엑셀 파일을 업로드하세요.",
)

if uploaded is None:
    st.info("CSV 또는 XLSX 파일을 업로드하면 인보이스 초안을 생성할 수 있습니다.")
    st.stop()

# 업로드된 파일이 바뀌면 이전 생성 결과 초기화
if "uploaded_name" not in st.session_state or st.session_state.uploaded_name != uploaded.name:
    st.session_state.uploaded_name = uploaded.name
    st.session_state.docx_bytes = None

# 업로드된 파일을 임시 경로에 저장 (read_data는 파일 경로 사용)
suffix = Path(uploaded.name).suffix.lower()
with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
    tmp.write(uploaded.getvalue())
    tmp_path = tmp.name

try:
    # 헤더 행 설정: 엑셀은 제목 행이 있는 경우가 많아 기본값 1
    header_row = st.number_input(
        "헤더로 사용할 행 (0=첫 번째 행, 1=두 번째 행 …)",
        min_value=0,
        max_value=5,
        value=1 if suffix == ".xlsx" else 0,
        help="엑셀에서 '제목 행' 다음이 컬럼명이면 1을 선택하세요.",
    )

    df = read_data(tmp_path, header_row=header_row)
    headers = get_headers(df)

    if df.empty:
        st.warning("데이터가 비어 있습니다.")
        st.stop()

    st.subheader("데이터 미리보기")
    st.caption(f"컬럼: {', '.join(headers)}")
    st.dataframe(df.head(20), use_container_width=True)

    # 인보이스에 사용할 행 선택
    row_options = list(range(len(df)))
    row_labels = []
    for i in row_options:
        # Invoice No. 또는 첫 번째 컬럼으로 라벨 생성
        inv_col = next((h for h in headers if "invoice" in h.lower() or "인보이스" in h), headers[0])
        val = df.iloc[i].get(inv_col, "")
        row_labels.append(f"행 {i + 1}: {_str(val)}")

    selected_idx = st.selectbox(
        "인보이스에 사용할 데이터 행을 선택하세요",
        options=row_options,
        format_func=lambda i: row_labels[i],
    )

    if st.button("인보이스 Word 파일 생성 (.docx)"):
        row = df.iloc[selected_idx]
        row_dict = row_to_dict(row, headers)
        template_data = build_template_data(row_dict, headers)

        with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as docx_tmp:
            create_invoice_document_from_template(template_data, docx_tmp.name)
            with open(docx_tmp.name, "rb") as f:
                st.session_state.docx_bytes = f.read()
            try:
                os.unlink(docx_tmp.name)
            except OSError:
                pass

        inv_no = _str(template_data.get("invoice_no", "invoice"))
        st.session_state.docx_filename = f"Commercial_Invoice_{inv_no}.docx"
        st.rerun()

    if st.session_state.get("docx_bytes"):
        st.download_button(
            label="📥 Word 파일 다운로드",
            data=st.session_state.docx_bytes,
            file_name=st.session_state.get("docx_filename", "Commercial_Invoice.docx"),
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
        st.success("인보이스가 생성되었습니다. 위 버튼으로 다운로드하세요.")
finally:
    try:
        os.unlink(tmp_path)
    except OSError:
        pass
