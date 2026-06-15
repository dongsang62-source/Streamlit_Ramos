# -*- coding: utf-8 -*-
"""화장품 영업 데이터 가공 로직 (엑셀 시트/그래프 생성)."""
from io import BytesIO

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows

# 원본 데이터 컬럼명
COL_DATE = "날짜"
COL_PRODUCT = "제품명"
COL_SALES = "매출액(만원)"
COL_MARGIN = "영업이익률(%)"

HEADER_FILL = PatternFill("solid", fgColor="4472C4")
HEADER_FONT = Font(color="FFFFFF", bold=True)
CENTER = Alignment(horizontal="center", vertical="center")


def load_dataframe(file) -> pd.DataFrame:
    """업로드된 엑셀 파일을 DataFrame으로 읽고 검증한다."""
    df = pd.read_excel(file)
    df.columns = [str(c).strip() for c in df.columns]
    required = {COL_DATE, COL_PRODUCT, COL_SALES, COL_MARGIN}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"필수 컬럼이 없습니다: {', '.join(missing)}")
    df[COL_DATE] = pd.to_datetime(df[COL_DATE])
    return df


def build_summaries(df: pd.DataFrame):
    """날짜별 / 제품별 요약 테이블을 만든다."""
    # 날짜 별 매출액 (합계 + 평균)
    by_date = (
        df.groupby(df[COL_DATE].dt.date)
        .agg(매출액합계=(COL_SALES, "sum"), 평균매출액=(COL_SALES, "mean"))
        .reset_index()
        .rename(columns={COL_DATE: "날짜"})
        .sort_values("날짜")
    )
    by_date["날짜"] = pd.to_datetime(by_date["날짜"]).dt.strftime("%Y-%m-%d")
    by_date["평균매출액"] = by_date["평균매출액"].round(1)

    # 제품명 별 매출액 (합계 + 평균영업이익률)
    by_product = (
        df.groupby(COL_PRODUCT)
        .agg(매출액합계=(COL_SALES, "sum"), 평균영업이익률=(COL_MARGIN, "mean"))
        .reset_index()
        .sort_values("매출액합계", ascending=False)
    )
    by_product["평균영업이익률"] = by_product["평균영업이익률"].round(2)
    return by_date, by_product


def _write_df(ws, df, start_row=1, start_col=1):
    """DataFrame을 시트에 기록하고 헤더 서식을 적용한다."""
    for r_off, row in enumerate(dataframe_to_rows(df, index=False, header=True)):
        for c_off, value in enumerate(row):
            cell = ws.cell(row=start_row + r_off, column=start_col + c_off, value=value)
            if r_off == 0:  # 헤더
                cell.fill = HEADER_FILL
                cell.font = HEADER_FONT
                cell.alignment = CENTER
    # 열 너비
    for c_off in range(len(df.columns)):
        ws.column_dimensions[ws.cell(row=start_row, column=start_col + c_off).column_letter].width = 16


def build_workbook(df: pd.DataFrame) -> bytes:
    """가공된 엑셀(원본 + 요약 시트 + 그래프)을 bytes로 반환한다."""
    by_date, by_product = build_summaries(df)

    wb = Workbook()

    # 1) 원본 데이터 시트
    ws_raw = wb.active
    ws_raw.title = "원본데이터"
    raw = df.copy()
    raw[COL_DATE] = raw[COL_DATE].dt.strftime("%Y-%m-%d")
    _write_df(ws_raw, raw)

    # 2-1) 제품별 매출 시트 + 평균 영업이익률 막대 그래프 (G5)
    ws_prod = wb.create_sheet("제품별_매출")
    _write_df(ws_prod, by_product)
    n_prod = len(by_product)
    bar = BarChart()
    bar.title = "제품명 별 평균 영업이익률(%)"
    bar.type = "col"
    bar.y_axis.title = "영업이익률(%)"
    bar.x_axis.title = "제품명"
    data = Reference(ws_prod, min_col=3, min_row=1, max_row=1 + n_prod)  # 평균영업이익률
    cats = Reference(ws_prod, min_col=1, min_row=2, max_row=1 + n_prod)  # 제품명
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.height = 8
    bar.width = 16
    ws_prod.add_chart(bar, "G5")

    # 2-2) 날짜별 매출 시트 + 평균 매출액 선 그래프 (G10)
    ws_date = wb.create_sheet("날짜별_매출")
    _write_df(ws_date, by_date)
    n_date = len(by_date)
    line = LineChart()
    line.title = "날짜 별 평균 매출액(만원)"
    line.y_axis.title = "평균 매출액(만원)"
    line.x_axis.title = "날짜"
    data = Reference(ws_date, min_col=3, min_row=1, max_row=1 + n_date)  # 평균매출액
    cats = Reference(ws_date, min_col=1, min_row=2, max_row=1 + n_date)  # 날짜
    line.add_data(data, titles_from_data=True)
    line.set_categories(cats)
    line.height = 8
    line.width = 18
    ws_date.add_chart(line, "G10")

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def summary_text(df: pd.DataFrame, max_chars: int = 6000) -> str:
    """챗봇이 참고할 데이터 요약 텍스트를 생성한다."""
    by_date, by_product = build_summaries(df)
    parts = []
    parts.append(f"총 거래 건수: {len(df)}건")
    parts.append(f"기간: {df[COL_DATE].min().date()} ~ {df[COL_DATE].max().date()}")
    parts.append(f"총 매출액: {df[COL_SALES].sum():,} 만원")
    parts.append(f"전체 평균 영업이익률: {df[COL_MARGIN].mean():.2f}%")
    parts.append("\n[제품별 요약]")
    parts.append(by_product.to_string(index=False))
    parts.append("\n[날짜별 요약]")
    parts.append(by_date.to_string(index=False))
    text = "\n".join(parts)
    return text[:max_chars]
