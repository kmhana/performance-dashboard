"""성과 지표 대시보드 v2 (대시보드_기획안_최종.docx 6장 화면 설계안 기준)

실행: streamlit run app_v2.py
데이터: data/쇼핑몰_주문_데이터_확장.xlsx (원본 엑셀을 복사한 파일, 읽기만 함)
"""
import math
import unicodedata
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

DATA_PATH = next((p for p in (Path(__file__).parent / "data").glob("*.xlsx") if unicodedata.normalize("NFC", p.name) == "쇼핑몰_주문_데이터_확장.xlsx"), Path(__file__).parent / "data" / "쇼핑몰_주문_데이터_확장.xlsx")  # 한글 파일 이름이 NFD로 저장돼도 찾음

# 목표 값 (기획안 5장)
TARGET_OFFSEASON = 70.0   # 비수기 달성률(%)
TARGET_DAYS = 2.5         # 배송일수(일)
TARGET_DELIVERY = 3.8     # 배송 평점(점)
TARGET_QUALITY = 3.5      # 의류 품질 평점(점)

OFFSEASON_MONTHS = [2, 3, 7, 11]
RATING_ITEMS = ["품질", "가격", "배송", "디자인", "응대"]
TOP_N = 4
OTHERS = "기타"
VIP_GRADE = "VIP"        # 회원등급 열에서 VIP를 나타내는 값
RATING_COLUMNS = [f"평점_{item}" for item in RATING_ITEMS]
ACHIEVED, NOT_ACHIEVED = "목표 달성", "목표 미달"

# 표시 규칙 (설계안 6.6)
BLUE = "#2F6FA8"
GRAY = "#C9D1D6"
RED = "#D0453A"
OFFSEASON_BG = "#EAEFF2"
SERIES_COLORS = [BLUE, "#E08A2E", "#3B9B6E", "#8C5BB5"]  # 매출 상위 4개 지역
OTHERS_COLOR = "#A7B1B7"                                  # 기타는 회색
CHART_HEIGHT = 280


# ---------------------------------------------------------------- 데이터
@st.cache_data
def load_data():
    orders = pd.read_excel(DATA_PATH, sheet_name="raw_주문")
    targets = pd.read_excel(DATA_PATH, sheet_name="월별_목표")

    # 월별_목표 시트 아래쪽의 합계·빈 행·안내 문구는 빼고 2025-01~12의 12행만 사용
    targets = targets[targets["월"].astype(str).str.fullmatch(r"\d{4}-\d{2}")].copy()

    # '2025-01' 형식의 월을 1~12 숫자로 변환
    orders["월번호"] = orders["월"].str[-2:].astype(int)
    targets["월번호"] = targets["월"].str[-2:].astype(int)
    return orders, targets


def fmt(value, unit):
    """소수 1자리로 표시(엑셀과 같은 반올림). 계산할 수 없는 값은 '–' (설계안 6.7)"""
    if pd.isna(value):
        return "–"
    rounded = Decimal(str(value)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    return f"{rounded}{unit}"


def monthly_mean(df, column, empty_reason):
    """월별 평균과 값이 없어 제외한 달.
    값이 없는 달은 차트에서 빼고, 이유(주문 없음 또는 empty_reason)를 함께 돌려줌 (설계안 6.7)"""
    s = df.groupby("월번호")[column].mean().reindex(MONTHS)
    order_months = set(df["월번호"])
    excluded = [(m, empty_reason if m in order_months else "주문 없음") for m in MONTHS if pd.isna(s[m])]
    values = pd.DataFrame({"월": [f"{m}월" for m in s.index], "값": s.values}).dropna(subset=["값"])
    return values, excluded


def excluded_note(excluded):
    """제외한 달을 이유별로 묶어 차트 아래에 적음. 예: 2·7월(리뷰 없음), 11월(주문 없음)"""
    if not excluded:
        return
    groups = {}
    for month, reason in excluded:
        groups.setdefault(reason, []).append(f"{month}")
    text = ", ".join(f"{'·'.join(months)}월({reason})" for reason, months in groups.items())
    st.caption(f"값이 없어 제외한 달: {text}")


# ---------------------------------------------------------------- 화면 요소
def metric_card(name, value, target, note):
    """지표 카드: 지표 이름 → 현재 값 → 목표 값 → 보조 문구 (설계안 6.3)"""
    with st.container(border=True):
        st.markdown(
            f"""
            <div style="line-height:1.35;padding-bottom:0.35rem">
              <div style="color:#6B7680;font-size:0.9rem">{name}</div>
              <div style="font-size:2.1rem;font-weight:700;margin:0.25rem 0 0.1rem">{value}</div>
              <div style="color:{BLUE};font-weight:700;font-size:0.95rem">목표 {target}</div>
              <div style="color:#8A949B;font-size:0.8rem;margin-top:0.15rem">{note}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )


def chart_header(title, note=""):
    right = f'<span style="color:#8A949B;font-size:0.8rem;font-weight:400">{note}</span>' if note else ""
    st.markdown(
        f'<div style="display:flex;justify-content:space-between;align-items:baseline;font-weight:700">'
        f"<span>{title}</span>{right}</div>",
        unsafe_allow_html=True,
    )


def section_title(text):
    st.markdown(f'<div style="font-weight:700;font-size:1.05rem;margin:0.4rem 0 0.2rem">{text}</div>',
                unsafe_allow_html=True)


def month_axis():
    return alt.X("월:N", sort=MONTH_LABELS, scale=alt.Scale(domain=MONTH_LABELS), title=None,
                 axis=alt.Axis(labelAngle=0))


def target_rule(target, label):
    """빨간 점선 목표선과 오른쪽 끝의 목표 값"""
    df = pd.DataFrame({"y": [target], "label": [label]})
    rule = alt.Chart(df).mark_rule(color=RED, strokeDash=[6, 4], size=1.5).encode(y="y:Q")
    text = (
        alt.Chart(df)
        .mark_text(align="right", baseline="bottom", dy=-4, color=RED, fontSize=12)
        .encode(y="y:Q", x=alt.value("width"), text="label:N")
    )
    return rule + text


def single_line_chart(df, y_title, y_domain, target, target_label, lower_is_better):
    """월별 선 차트 한 개 (설계안 6.4)
    - 값이 없는 달은 가로축에서 빼고 남은 달끼리 선을 이음
    - 목표를 달성한 달의 점은 빨강, 못 미친 달은 파랑 (배송일수는 목표 이하, 배송 평점은 목표 이상이 달성)"""
    df = df.copy()
    achieved = df["값"] <= target if lower_is_better else df["값"] >= target
    df["달성"] = achieved.map({True: ACHIEVED, False: NOT_ACHIEVED})
    x = alt.X("월:N", sort=df["월"].tolist(), scale=alt.Scale(domain=df["월"].tolist()), title=None,
              axis=alt.Axis(labelAngle=0))
    y = alt.Y("값:Q", title=y_title, scale=alt.Scale(domain=y_domain))
    line = alt.Chart(df).mark_line(color=BLUE, strokeWidth=2).encode(x=x, y=y)
    points = alt.Chart(df).mark_point(filled=True, size=60, opacity=1).encode(
        x=x, y=y,
        color=alt.Color("달성:N", scale=alt.Scale(domain=[ACHIEVED, NOT_ACHIEVED], range=[RED, BLUE]),
                        legend=alt.Legend(title=None, orient="top", direction="horizontal")),
    )
    return (line + points + target_rule(target, target_label)).properties(height=CHART_HEIGHT)


def region_sales_chart(df, series_order, colors):
    """지역별 월별 매출 선 차트. 비수기 4개월은 배경을 옅게 칠함 (설계안 6.3)"""
    offseason = pd.DataFrame({"월": [f"{m}월" for m in OFFSEASON_MONTHS]})
    background = alt.Chart(offseason).mark_rect(color=OFFSEASON_BG).encode(x=month_axis())
    enc = dict(
        x=month_axis(),
        y=alt.Y("매출액(만 원):Q", title="매출액(만 원)", scale=alt.Scale(zero=True)),
        color=alt.Color("지역:N", scale=alt.Scale(domain=series_order, range=colors),
                        sort=series_order, legend=alt.Legend(title=None, orient="top", direction="horizontal")),
    )
    line = alt.Chart(df).mark_line(strokeWidth=2).encode(**enc)
    points = alt.Chart(df).mark_point(filled=True, size=35, opacity=1).encode(**enc)
    return (background + line + points).properties(height=CHART_HEIGHT)


def bar_chart(df, x, y, order, highlight, target, target_label, y_title, y_max):
    """막대 차트: highlight 막대만 진한 파랑, 목표선 표시"""
    color = alt.condition(alt.datum[x] == highlight, alt.value(BLUE), alt.value(GRAY))
    bars = (
        alt.Chart(df)
        .mark_bar(size=36)
        .encode(
            x=alt.X(f"{x}:N", scale=alt.Scale(domain=order), sort=order, title=None,
                    axis=alt.Axis(labelAngle=0)),
            y=alt.Y(f"{y}:Q", scale=alt.Scale(domain=[0, y_max]), title=y_title),
            color=color,
        )
    )
    return (bars + target_rule(target, target_label)).properties(height=CHART_HEIGHT)


# ---------------------------------------------------------------- 화면
st.set_page_config(page_title="성과 지표 대시보드", layout="wide")

all_orders, targets = load_data()

# 월 목록과 평점 최댓값은 데이터에서 구함
MONTHS = sorted(targets["월번호"].unique())
MONTH_LABELS = [f"{m}월" for m in MONTHS]
RATING_MAX = all_orders[RATING_COLUMNS].max().max()

# 상단: 제목, VIP 주문 제외, 탭 (설계안 6.2)
st.title("성과 지표 대시보드")
st.caption("보고서 개선안의 성과 지표를 지역별로 확인합니다")
exclude_vip = st.checkbox("VIP 주문 제외", key="exclude_vip")
orders = all_orders[all_orders["회원등급"] != VIP_GRADE] if exclude_vip else all_orders

# 지역 순서: 연간 매출이 큰 순서 (전체 지역 탭의 범례와 지역 필터가 함께 사용)
sales_by_region = orders.groupby("지역")["매출액(원)"].sum().sort_values(ascending=False)
regions = sales_by_region.index.tolist()

tab_all, tab_delivery = st.tabs(["전체 지역", "지역별 배송"])

# ================================================================ 전체 지역 탭 (설계안 6.3)
with tab_all:
    # 비수기 달성률: 2·3·7·11월 매출액 합계 ÷ 같은 4개월 매출목표 합계
    offseason_sales = orders.loc[orders["월번호"].isin(OFFSEASON_MONTHS), "매출액(원)"].sum()
    offseason_target = targets.loc[targets["월번호"].isin(OFFSEASON_MONTHS), "매출목표(원)"].sum()
    offseason_rate = offseason_sales / offseason_target * 100 if offseason_target else float("nan")

    # 의류 품질 평점: 의류 주문 중 리뷰가 있는 주문의 평균
    clothing = orders[orders["카테고리"] == "의류"]
    clothing_reviews = clothing.dropna(subset=["평점_품질"])
    quality = clothing_reviews["평점_품질"].mean()

    c1, c2 = st.columns(2)
    with c1:
        metric_card("비수기 달성률", fmt(offseason_rate, "%"), f"{TARGET_OFFSEASON:.0f}%", "2·3·7·11월 기준")
    with c2:
        metric_card("의류 품질 평점", fmt(quality, "점"), f"{TARGET_QUALITY}점", f"리뷰 {len(clothing_reviews)}건")

    left, right = st.columns(2)
    with left:
        with st.container(border=True):
            chart_header("지역별 월별 매출 (만 원)", "회색 배경: 비수기 달")
            # 매출 상위 4개 지역은 그대로, 나머지 지역은 '기타'로 합침
            top = regions[:TOP_N]
            sales = orders.assign(지역=orders["지역"].where(orders["지역"].isin(top), OTHERS))
            series_order = top + [OTHERS]
            monthly_sales = (
                sales.groupby(["지역", "월번호"])["매출액(원)"].sum()
                .reindex(pd.MultiIndex.from_product([series_order, MONTHS], names=["지역", "월번호"]),
                         fill_value=0)   # 주문이 없는 달은 매출 0 (설계안 6.7)
                .reset_index()
            )
            monthly_sales["월"] = monthly_sales["월번호"].astype(str) + "월"
            monthly_sales["매출액(만 원)"] = (monthly_sales["매출액(원)"] / 10_000).round(1)
            colors = SERIES_COLORS[:len(top)] + [OTHERS_COLOR]
            st.altair_chart(region_sales_chart(monthly_sales, series_order, colors), width="stretch")

    with right:
        with st.container(border=True):
            chart_header("의류 평점 항목별 (점)")
            item_means = pd.DataFrame({
                "항목": RATING_ITEMS,
                "평균 평점": [clothing[f"평점_{item}"].mean() for item in RATING_ITEMS],
            })
            st.altair_chart(
                bar_chart(item_means, "항목", "평균 평점", RATING_ITEMS, "품질",
                          TARGET_QUALITY, f"목표 {TARGET_QUALITY}점", "평균 평점(점)", RATING_MAX),
                width="stretch",
            )

# ================================================================ 지역별 배송 탭 (설계안 6.4)
with tab_delivery:
    # 배송일수 세로축: 모든 지역의 월별 평균 중 가장 큰 값까지 (지역을 바꿔도 같은 범위)
    max_days = orders.groupby(["지역", "월번호"])["배송일수"].mean().max()
    days_domain = [0, math.ceil(max(max_days, TARGET_DAYS))]
    rating_domain = [0, RATING_MAX]

    # 고른 지역
    section_title("고른 지역")
    f_col, c1, c2 = st.columns([1, 1.5, 1.5], vertical_alignment="center")
    with f_col:
        # 처음 열면 목록의 첫 지역 (5.1 예외 처리). key를 주어 탭을 바꿔도 고른 지역을 유지
        region = st.selectbox("지역", regions, index=0, key="region")

    selected = orders[orders["지역"] == region]
    avg_days = selected["배송일수"].mean()
    delivery_reviews = selected["평점_배송"].dropna()
    avg_delivery = delivery_reviews.mean()

    with c1:
        metric_card("배송일수", fmt(avg_days, "일"), f"{TARGET_DAYS}일", f"{region} 평균")
    with c2:
        delivery_value = "리뷰 없음" if delivery_reviews.empty else fmt(avg_delivery, "점")
        metric_card("배송 평점", delivery_value, f"{TARGET_DELIVERY}점",
                    f"{region} 평균 · 리뷰 {len(delivery_reviews)}건")

    bottom_left, bottom_right = st.columns(2)
    with bottom_left:
        with st.container(border=True):
            chart_header(f"{region}의 월별 배송일수 (일)")
            days, days_excluded = monthly_mean(selected, "배송일수", "배송 전 주문만 있음")
            st.altair_chart(
                single_line_chart(days, "평균 배송일수(일)", days_domain,
                                  TARGET_DAYS, f"목표 {TARGET_DAYS}일", lower_is_better=True),
                width="stretch",
            )
            excluded_note(days_excluded)
    with bottom_right:
        with st.container(border=True):
            chart_header(f"{region}의 월별 배송 평점 (점)")
            if delivery_reviews.empty:
                # 리뷰가 하나도 없는 지역 (설계안 6.7)
                st.markdown(
                    f'<div style="height:{CHART_HEIGHT + 20}px;display:flex;align-items:center;'
                    f'justify-content:center;color:#8A949B">리뷰가 없어 표시할 값이 없습니다</div>',
                    unsafe_allow_html=True,
                )
            else:
                ratings, ratings_excluded = monthly_mean(selected, "평점_배송", "리뷰 없음")
                st.altair_chart(
                    single_line_chart(ratings, "평균 배송 평점(점)", rating_domain,
                                      TARGET_DELIVERY, f"목표 {TARGET_DELIVERY}점", lower_is_better=False),
                    width="stretch",
                )
                excluded_note(ratings_excluded)
