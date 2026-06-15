# -*- coding: utf-8 -*-
"""화장품 영업 데이터 분석 - 메인 페이지 (업로드 / 가공 / 다운로드 / 메일 발송)."""
import smtplib
from email.message import EmailMessage

import pandas as pd
import streamlit as st

from processing import build_summaries, build_workbook, load_dataframe

st.set_page_config(page_title="화장품 영업 데이터 분석", page_icon="💄", layout="wide")

st.title("💄 화장품 영업 데이터 분석")
st.caption("엑셀 파일을 업로드하면 요약 시트와 그래프가 포함된 엑셀을 생성하고, 다운로드/메일 발송할 수 있습니다.")

# ---------------------------------------------------------------- 업로드
uploaded = st.file_uploader("화장품_영업_데이터 엑셀 파일 업로드 (.xlsx)", type=["xlsx"])

if uploaded is None:
    st.info("⬆️ 엑셀 파일을 업로드해 주세요.")
    st.stop()

try:
    df = load_dataframe(uploaded)
except Exception as e:
    st.error(f"파일을 읽는 중 오류가 발생했습니다: {e}")
    st.stop()

# 챗봇 페이지에서 재사용하도록 세션에 저장
st.session_state["df"] = df

st.success(f"업로드 완료! 총 {len(df):,}건의 데이터를 읽었습니다.")

# ---------------------------------------------------------------- 요약 미리보기
by_date, by_product = build_summaries(df)

c1, c2 = st.columns(2)
with c1:
    st.subheader("📅 날짜 별 매출액")
    st.dataframe(by_date, use_container_width=True, hide_index=True)
    st.line_chart(by_date.set_index("날짜")["평균매출액"], height=260)
with c2:
    st.subheader("🧴 제품명 별 매출액")
    st.dataframe(by_product, use_container_width=True, hide_index=True)
    st.bar_chart(by_product.set_index("제품명")["평균영업이익률"], height=260)

# ---------------------------------------------------------------- 엑셀 생성/다운로드
st.divider()
st.subheader("📥 가공된 엑셀 다운로드")
st.write(
    "생성되는 엑셀 구성: **원본데이터**, **제품별_매출**(G5 평균 영업이익률 막대그래프), "
    "**날짜별_매출**(G10 평균 매출액 선그래프)"
)

excel_bytes = build_workbook(df)
st.session_state["excel_bytes"] = excel_bytes

st.download_button(
    label="⬇️ 가공된 엑셀 파일 다운로드",
    data=excel_bytes,
    file_name="화장품_영업_데이터_가공.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)

# ---------------------------------------------------------------- 메일 발송
st.divider()
st.subheader("📧 엑셀 파일 메일 발송")
st.caption(
    "Gmail 기준: 2단계 인증 후 발급한 **앱 비밀번호**(16자리)를 사용하세요. "
    "비밀번호는 저장되지 않으며 발송에만 사용됩니다."
)

with st.form("mail_form"):
    mc1, mc2 = st.columns(2)
    with mc1:
        sender = st.text_input("보내는 사람 이메일 (Gmail)", placeholder="me@gmail.com")
        app_pw = st.text_input("앱 비밀번호", type="password")
    with mc2:
        receiver = st.text_input("받는 사람 이메일", placeholder="someone@example.com")
        subject = st.text_input("제목", value="화장품 영업 데이터 분석 결과")
    body = st.text_area("본문", value="첨부된 가공 엑셀 파일을 확인해 주세요.", height=100)
    smtp_host = st.text_input("SMTP 서버", value="smtp.gmail.com")
    smtp_port = st.number_input("SMTP 포트", value=465, step=1)
    submitted = st.form_submit_button("✉️ 메일 보내기", type="primary")

if submitted:
    if not (sender and app_pw and receiver):
        st.error("보내는 사람, 앱 비밀번호, 받는 사람을 모두 입력해 주세요.")
    else:
        try:
            msg = EmailMessage()
            msg["From"] = sender
            msg["To"] = receiver
            msg["Subject"] = subject
            msg.set_content(body)
            msg.add_attachment(
                excel_bytes,
                maintype="application",
                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename="화장품_영업_데이터_가공.xlsx",
            )
            with smtplib.SMTP_SSL(smtp_host, int(smtp_port)) as server:
                server.login(sender, app_pw)
                server.send_message(msg)
            st.success(f"✅ {receiver} 로 메일을 발송했습니다.")
        except Exception as e:
            st.error(f"메일 발송 실패: {e}")

st.divider()
st.info("💬 왼쪽 사이드바의 **챗봇** 페이지에서 이 데이터에 대해 질문할 수 있습니다.")
