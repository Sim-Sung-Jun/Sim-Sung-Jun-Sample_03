# ──────────────────────────────────────────────────────────────
#  자동 실행 부트스트랩
#  더블클릭 or  python topic02_rank_ctr_cvr.py  로 실행하면
#  streamlit이 없으면 설치하고, 자기 자신을 streamlit으로 재실행해요.
# ──────────────────────────────────────────────────────────────
import subprocess, sys, os

def _is_streamlit() -> bool:
    """현재 프로세스가 streamlit context 안에서 돌고 있는지 확인"""
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        return get_script_run_ctx() is not None
    except Exception:
        return False

if not _is_streamlit():
    # 1) streamlit 패키지 확인 & 없으면 설치
    try:
        import streamlit  # noqa: F401
    except ImportError:
        print("streamlit 설치 중...")
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install",
             "streamlit", "plotly", "openpyxl", "pandas", "numpy", "--quiet"]
        )

    # 2) 자기 자신을 streamlit run 으로 재실행 (더블클릭 시 새 터미널 없이도 동작)
    print("대시보드 시작 중... 브라우저가 자동으로 열립니다 → http://localhost:8501")
    result = subprocess.run(
        [sys.executable, "-m", "streamlit", "run", __file__,
         "--server.headless", "false",
         "--browser.gatherUsageStats", "false"],
        cwd=os.path.dirname(os.path.abspath(__file__)),
    )
    sys.exit(result.returncode)

# ──────────────────────────────────────────────────────────────
#  여기서부터는 streamlit 컨텍스트 안에서 실행되는 실제 앱 코드
# ──────────────────────────────────────────────────────────────
from io import BytesIO
from pathlib import Path

import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import openpyxl
import numpy as np

# 스크립트/상위 폴더에서 순서대로 찾음 (저장 시 파일명이 달라져도 동작)
_DATA_XLSX_NAMES = (
    "핵심상품_성장일지_클릭율,전환율 수정버젼.xlsx",
    "핵심상품_성장일지_클릭율_전환율_수정버젼.xlsx",
)


def _find_workbook_in_dir(d: Path) -> Path | None:
    for name in _DATA_XLSX_NAMES:
        p = d / name
        if p.is_file():
            return p
    fuzzy = sorted(
        d.glob("핵심상품_성장일지_*.xlsx"),
        key=lambda x: x.stat().st_mtime,
        reverse=True,
    )
    if not fuzzy:
        return None
    if len(fuzzy) == 1:
        return fuzzy[0]
    revision = [x for x in fuzzy if "수정" in x.name]
    if revision:
        return max(revision, key=lambda x: x.stat().st_mtime)
    return fuzzy[0]


def _find_workbook_on_disk() -> Path | None:
    cur = Path(__file__).resolve().parent
    for _ in range(15):
        found = _find_workbook_in_dir(cur)
        if found is not None:
            return found
        parent = cur.parent
        if parent == cur:
            break
        cur = parent
    return None


def _df_from_workbook(wb):
    ws = wb.active
    h = [c.value for c in ws[1]]
    df = pd.DataFrame(list(ws.iter_rows(min_row=2, values_only=True)), columns=h)
    df["날짜"] = pd.to_datetime(df["시작날짜"])
    return df


st.set_page_config(
    page_title="순위가 오르면 CTR·CVR도 오를까?",
    page_icon="📊",
    layout="wide",
)

st.markdown("""
<style>
    header[data-testid="stHeader"] { display:none !important; }
    .stAppToolbar { display:none !important; }
    #MainMenu { visibility:hidden !important; }
    footer { visibility:hidden !important; }
    .block-container { padding:2rem 2.5rem 4rem !important; max-width:1100px !important; }
    .stApp { background-color:#f8f9fa !important; }
    div[data-testid="stSidebar"] > div { background-color:#fff; border-right:1px solid #e9ecef; }

    .page-head {
      border-bottom: 2px solid #dee2e6;
      padding-bottom: 14px;
      margin: 0 0 20px 0;
    }
    .page-title { font-size:24px; font-weight:800; color:#212529; margin:0; line-height:1.35; }

    .kpi-card  { background:#fff; border:1px solid #e9ecef; border-radius:12px;
                 padding:16px 20px; margin-bottom:8px; }
    .kpi-label { font-size:11px; color:#868e96; margin-bottom:4px; }
    .kpi-value { font-size:24px; font-weight:800; margin-bottom:4px; line-height:1; }
    .kpi-desc  { font-size:11px; color:#868e96; }
    .kpi-badge { display:inline-block; font-size:10px; font-weight:700;
                 padding:2px 9px; border-radius:20px; margin-top:6px; }

    .chart-card  { background:#fff; border:1px solid #e9ecef; border-radius:12px;
                   padding:16px 18px; margin-bottom:12px; }
    .chart-title { font-size:13px; font-weight:700; color:#212529; margin-bottom:3px; }
    .chart-sub   { font-size:11px; color:#868e96; margin-bottom:4px; }
    .view-badge  { display:inline-block; font-size:10px; font-weight:700;
                   padding:2px 9px; border-radius:20px; margin-bottom:6px;
                   background:#f1f3f5; color:#495057; }

    .chart-summary {
      margin-top: 12px;
      padding: 12px 14px;
      background: #fff;
      border: 1px solid #e9ecef;
      border-radius: 10px;
      font-size: 12px;
      color: #495057;
      line-height: 1.65;
      box-shadow: 0 1px 2px rgba(0,0,0,0.04);
    }
    .chart-summary-label {
      display: block;
      font-size: 10px;
      font-weight: 700;
      letter-spacing: 0.05em;
      color: #868e96;
      margin-bottom: 6px;
    }

    .tl3-wrap {
      margin-top: 36px;
      padding: 0;
      background: #fff;
      border-radius: 16px;
      border: 1px solid #e9ecef;
      box-shadow: 0 6px 22px rgba(25, 113, 194, 0.07);
      overflow: hidden;
    }
    .tl3-accent {
      height: 4px;
      background: linear-gradient(90deg, #1971c2 0%, #4dabf7 100%);
    }
    .tl3-inner { padding: 18px 22px 20px; }
    .tl3-kicker {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 8px;
      margin-bottom: 14px;
    }
    .tl3-badge {
      font-size: 11px;
      font-weight: 800;
      letter-spacing: 0.18em;
      color: #fff;
      background: #1971c2;
      padding: 6px 14px;
      border-radius: 6px;
    }
    .tl3-os {
      font-size: 10px;
      font-weight: 700;
      letter-spacing: 0.1em;
      color: #868e96;
    }
    .tl3-line {
      display: flex;
      gap: 12px;
      align-items: flex-start;
      padding: 13px 14px;
      margin-bottom: 8px;
      background: #f8fafc;
      border-radius: 12px;
      border: 1px solid #e9ecef;
      font-size: 14px;
      font-weight: 500;
      color: #343a40;
      line-height: 1.65;
    }
    .tl3-line:last-child { margin-bottom: 0; }
    .tl3-n {
      flex-shrink: 0;
      width: 28px;
      height: 28px;
      border-radius: 8px;
      background: #e7f1ff;
      color: #1971c2;
      font-size: 13px;
      font-weight: 800;
      text-align: center;
      line-height: 28px;
    }
    .tl3-line strong { color: #1864ab; font-weight: 800; }
</style>
""", unsafe_allow_html=True)

# ── 데이터 로드 ──────────────────────────────────────────────
@st.cache_data
def load_data_from_path(path_str: str):
    wb = openpyxl.load_workbook(path_str, read_only=False, data_only=False)
    return _df_from_workbook(wb)


_disk_path = _find_workbook_on_disk()
_workbook_display_name = ""
if _disk_path is not None:
    df = load_data_from_path(str(_disk_path))
    _workbook_display_name = _disk_path.name
else:
    _hint = " / ".join(f"`{n}`" for n in _DATA_XLSX_NAMES)
    st.warning(
        f"성장일지 엑셀을 찾지 못했어요 (시도한 파일명: {_hint}). "
        "이 `.py`와 같은 폴더(또는 상위 폴더)에 두거나, 아래에서 선택해 주세요."
    )
    _up = st.file_uploader("엑셀 파일 선택 (.xlsx)", type=["xlsx"], key="growth_xlsx")
    if _up is None:
        st.info("위에서 `.xlsx` 파일을 고르면 분석 화면이 나와요.")
        st.stop()
    _workbook_display_name = _up.name
    _wb = openpyxl.load_workbook(BytesIO(_up.getvalue()), read_only=False, data_only=False)
    df = _df_from_workbook(_wb)

df = df.sort_values("날짜").reset_index(drop=True)

# ── 핵심 지표 계산 ────────────────────────────────────────────
corr_ctr = df["순위"].corr(df["CTR(%)"])
corr_cvr = df["순위"].corr(df["CVR(%)"])
gold_df  = df[(df["순위"] <= 10) & (df["CTR(%)"] >= 8) & (df["CVR(%)"] >= 8)]
n_gold   = len(gold_df)

# 순위 역수 (1위=52, 52위=1) — 차트에서 "위로 갈수록 좋음" 표현
df["순위_역"] = 53 - df["순위"]

# 순위 구간 레이블
def rank_band(r):
    if r <= 5:   return "1~5위"
    if r <= 15:  return "6~15위"
    if r <= 30:  return "16~30위"
    if r <= 45:  return "31~45위"
    return "46위+"

df["순위구간"] = df["순위"].apply(rank_band)
band_order = ["1~5위", "6~15위", "16~30위", "31~45위", "46위+"]
band_avg = (
    df.groupby("순위구간")[["CTR(%)", "CVR(%)"]].mean()
    .reindex(band_order)
    .reset_index()
)

# ── 공통 차트 스타일 ──────────────────────────────────────────
PLOT_BG    = "rgba(0,0,0,0)"
PAPER_BG   = "rgba(0,0,0,0)"
FONT_COLOR = "#495057"
GRID_COLOR = "rgba(180,180,180,0.15)"
BLUE       = "#1971c2"
BLUE_DIM   = "rgba(55,138,221,0.18)"
GREEN      = "#1D9E75"
GREEN_DIM  = "rgba(29,158,117,0.18)"
AMBER      = "#BA7517"
AMBER_DIM  = "rgba(186,117,23,0.22)"
GOLD_HL    = "#e67700"


def base_layout(h=280, yaxis=None, xaxis=None, **kw):
    ydef = dict(gridcolor=GRID_COLOR, zeroline=False)
    if yaxis:
        ydef = {**ydef, **yaxis}
    xdef = dict(showgrid=False, zeroline=False)
    if xaxis:
        xdef = {**xdef, **xaxis}
    showlegend = kw.pop("showlegend", False)
    margin = dict(l=10, r=10, t=10, b=10)
    _m = kw.pop("margin", None)
    if isinstance(_m, dict):
        margin = {**margin, **_m}
    return dict(
        plot_bgcolor=PLOT_BG, paper_bgcolor=PAPER_BG,
        font=dict(family="Arial", size=11, color=FONT_COLOR),
        margin=margin,
        showlegend=showlegend,
        height=h,
        xaxis=xdef,
        yaxis=ydef,
        **kw
    )


# ── 사이드바 ──────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### 심갈량 OS")
    st.markdown('<p style="font-size:12px;color:#868e96;margin-top:-8px;">핵심상품 · 성장일지</p>',
                unsafe_allow_html=True)
    st.markdown("---")
    st.markdown("**분석 주제**")
    st.markdown("""
    <div style="font-size:12px;color:#1971c2;font-weight:700;
                padding:7px 10px;background:#dbe9ff;border-radius:8px;margin-bottom:4px;">
      📊 주제 02 · 순위→CTR·CVR 인과 분석
    </div>
    """, unsafe_allow_html=True)
    st.markdown("---")
    st.markdown(f"""
    <p style="font-size:12px;color:#495057;line-height:1.8;">
    기간: 2025-12-29 ~ 2026-12-21<br>
    총 52주 · 총각김치 5kg<br><br>
    데이터: {_workbook_display_name}<br>
    (시트 첫 행 기준 자동 로드)
    </p>
    """, unsafe_allow_html=True)

# ── 페이지 헤더 ───────────────────────────────────────────────
st.markdown(
    '<div class="page-head">'
    '<div class="page-title">순위가 오르면<br>클릭률(CTR)·전환율(CVR)도 오를까?</div>'
    "</div>",
    unsafe_allow_html=True,
)

# ── KPI 카드 3개 ──────────────────────────────────────────────
k1, k2, k3 = st.columns(3)
with k1:
    st.markdown(f"""
    <div class="kpi-card" style="border-left:4px solid #1971c2;">
      <div class="kpi-label">순위 ↔ CTR 상관계수</div>
      <div class="kpi-value" style="color:#1971c2;">{corr_ctr:.2f}</div>
      <span class="kpi-badge" style="background:#dbe9ff;color:#1971c2;">매우 강한 음의 상관</span>
    </div>""", unsafe_allow_html=True)
with k2:
    st.markdown(f"""
    <div class="kpi-card" style="border-left:4px solid #12b886;">
      <div class="kpi-label">순위 ↔ CVR 상관계수</div>
      <div class="kpi-value" style="color:#0ca678;">{corr_cvr:.2f}</div>
      <span class="kpi-badge" style="background:#d3f9d8;color:#0ca678;">매우 강한 음의 상관</span>
    </div>""", unsafe_allow_html=True)
with k3:
    st.markdown(f"""
    <div class="kpi-card" style="border-left:4px solid #e67700;">
      <div class="kpi-label">트리플 황금 구간</div>
      <div class="kpi-value" style="color:#e67700;">{n_gold}주</div>
      <span class="kpi-badge" style="background:#fff3bf;color:#e67700;">TOP10 + CTR·CVR 8%+</span>
    </div>""", unsafe_allow_html=True)


# ── 차트 렌더 헬퍼 ────────────────────────────────────────────
def render_chart(title, sub, badge, fig, summary: str):
    st.markdown('<div class="chart-card">', unsafe_allow_html=True)
    st.markdown(f'<span class="view-badge">{badge}</span>', unsafe_allow_html=True)
    st.markdown(f'<div class="chart-title">{title}</div>', unsafe_allow_html=True)
    st.markdown(f'<div class="chart-sub">{sub}</div>', unsafe_allow_html=True)
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
    st.markdown(
        f'<div class="chart-summary">'
        f'<span class="chart-summary-label">핵심요약</span>'
        f"{summary}"
        f"</div>",
        unsafe_allow_html=True,
    )
    st.markdown("</div>", unsafe_allow_html=True)


# ── 6개 관점 차트 (2열 그리드) ───────────────────────────────
pairs = ["관점 1", "관점 2", "관점 3", "관점 4", "관점 5", "관점 6"]
date_labels = df["날짜"].dt.strftime("%m/%d").tolist()

for i in range(0, len(pairs), 2):
    chunk = pairs[i:i+2]
    cols = st.columns(2)

    for col, view_key in zip(cols, chunk):
        with col:

            # ── 관점 1: 순위 + CTR 이중축 꺾은선 ──
            if view_key == "관점 1":
                fig = go.Figure()
                fig.add_trace(go.Scatter(
                    x=date_labels, y=df["순위_역"],
                    name="순위(역수)", yaxis="y",
                    line=dict(color=BLUE, width=2.5),
                    fill="tozeroy", fillcolor="rgba(55,138,221,0.08)",
                    mode="lines",
                ))
                fig.add_trace(go.Scatter(
                    x=date_labels, y=df["CTR(%)"],
                    name="CTR(%)", yaxis="y2",
                    line=dict(color=AMBER, width=2, dash="dot"),
                    mode="lines",
                ))
                fig.update_layout(**base_layout(
                    showlegend=True,
                    legend=dict(orientation="h", x=0.5, xanchor="center",
                                y=1.14, yanchor="top", font=dict(size=10)),
                    margin=dict(l=10, r=10, t=44, b=10),
                    yaxis=dict(title="순위 역수", gridcolor=GRID_COLOR,
                               zeroline=False),
                    yaxis2=dict(
                        title=dict(text="CTR(%)", font=dict(color=AMBER)),
                        overlaying="y",
                        side="right",
                        showgrid=False,
                        zeroline=False,
                        tickfont=dict(color=AMBER),
                    ),
                ))
                render_chart(
                    "순위와 CTR, 같이 움직였나?",
                    "주별 순위(역수)와 클릭률 동시 추이",
                    "관점 1 · 순위×CTR 흐름",
                    fig,
                    summary=(
                        "파란 면적(순위 역수)과 점선(CTR)이 거의 같은 타이밍에 함께 올라가요. "
                        "특히 <strong>순위 30위 돌파 구간(3월 말)</strong>에서 CTR 급등이 뚜렷합니다."
                    ),
                )

            # ── 관점 2: 순위 + CVR 이중축 꺾은선 ──
            elif view_key == "관점 2":
                fig = go.Figure()
                fig.add_trace(go.Scatter(
                    x=date_labels, y=df["순위_역"],
                    name="순위(역수)", yaxis="y",
                    line=dict(color=BLUE, width=2.5),
                    fill="tozeroy", fillcolor="rgba(55,138,221,0.08)",
                    mode="lines",
                ))
                fig.add_trace(go.Scatter(
                    x=date_labels, y=df["CVR(%)"],
                    name="CVR(%)", yaxis="y2",
                    line=dict(color=GREEN, width=2, dash="dot"),
                    mode="lines",
                ))
                fig.update_layout(**base_layout(
                    showlegend=True,
                    legend=dict(orientation="h", x=0.5, xanchor="center",
                                y=1.14, yanchor="top", font=dict(size=10)),
                    margin=dict(l=10, r=10, t=44, b=10),
                    yaxis=dict(title="순위 역수", gridcolor=GRID_COLOR,
                               zeroline=False),
                    yaxis2=dict(
                        title=dict(text="CVR(%)", font=dict(color=GREEN)),
                        overlaying="y",
                        side="right",
                        showgrid=False,
                        zeroline=False,
                        tickfont=dict(color=GREEN),
                    ),
                ))
                render_chart(
                    "순위와 CVR, 같이 움직였나?",
                    "주별 순위(역수)와 전환율 동시 추이",
                    "관점 2 · 순위×CVR 흐름",
                    fig,
                    summary=(
                        "CVR도 순위와 함께 올라가요. "
                        "다만 <strong>1위 안착 이후엔 CVR이 9~9.5% 사이에서 수렴</strong>하는데, "
                        "이건 순위 효과가 포화된 뒤 콘텐츠·가격이 미세 차이를 만드는 구간이에요."
                    ),
                )

            # ── 관점 3: 순위 vs CTR 산점도 ──
            elif view_key == "관점 3":
                colors_ctr = [
                    BLUE if r <= 10 else "rgba(55,138,221,0.35)"
                    for r in df["순위"]
                ]
                sizes_ctr = [10 if r <= 10 else 7 for r in df["순위"]]
                fig = go.Figure(go.Scatter(
                    x=df["순위_역"],
                    y=df["CTR(%)"],
                    mode="markers",
                    marker=dict(color=colors_ctr, size=sizes_ctr,
                                line=dict(color="white", width=0.5)),
                    hovertemplate="순위: %{customdata}위<br>CTR: %{y:.2f}%<extra></extra>",
                    customdata=df["순위"],
                ))
                fig.update_layout(**base_layout(
                    xaxis=dict(title="순위 역수 (클수록 1위에 가까움)",
                               showgrid=True, gridcolor=GRID_COLOR, zeroline=False),
                    yaxis=dict(title="CTR(%)", gridcolor=GRID_COLOR,
                               zeroline=False, range=[0, 11]),
                ))
                render_chart(
                    "순위가 높을수록 CTR도 높은가?",
                    "각 점 = 1주 / 진한 점 = TOP10 구간",
                    "관점 3 · 순위×CTR 산점도",
                    fig,
                    summary=(
                        "점들이 오른쪽 위로 뚜렷하게 모여있어요. "
                        "상관계수 <strong>{:.2f}</strong> — "
                        "순위가 오를수록 CTR이 거의 비례해서 높아집니다.".format(corr_ctr)
                    ),
                )

            # ── 관점 4: 순위 vs CVR 산점도 ──
            elif view_key == "관점 4":
                colors_cvr = [
                    GREEN if r <= 10 else "rgba(29,158,117,0.35)"
                    for r in df["순위"]
                ]
                sizes_cvr = [10 if r <= 10 else 7 for r in df["순위"]]
                fig = go.Figure(go.Scatter(
                    x=df["순위_역"],
                    y=df["CVR(%)"],
                    mode="markers",
                    marker=dict(color=colors_cvr, size=sizes_cvr,
                                line=dict(color="white", width=0.5)),
                    hovertemplate="순위: %{customdata}위<br>CVR: %{y:.2f}%<extra></extra>",
                    customdata=df["순위"],
                ))
                fig.update_layout(**base_layout(
                    xaxis=dict(title="순위 역수 (클수록 1위에 가까움)",
                               showgrid=True, gridcolor=GRID_COLOR, zeroline=False),
                    yaxis=dict(title="CVR(%)", gridcolor=GRID_COLOR,
                               zeroline=False, range=[0, 11]),
                ))
                render_chart(
                    "순위가 높을수록 CVR도 높은가?",
                    "각 점 = 1주 / 진한 점 = TOP10 구간",
                    "관점 4 · 순위×CVR 산점도",
                    fig,
                    summary=(
                        "1위 구간(오른쪽 끝) 점들이 <strong>9~9.5% 사이에 수렴</strong>해요. "
                        "상관계수 <strong>{:.2f}</strong> — "
                        "CVR도 강하게 연동되지만 천장이 CTR보다 뚜렷합니다.".format(corr_cvr)
                    ),
                )

            # ── 관점 5: 순위 구간별 평균 CTR·CVR 막대 ──
            elif view_key == "관점 5":
                fig = go.Figure()
                fig.add_trace(go.Bar(
                    name="평균 CTR(%)",
                    x=band_avg["순위구간"],
                    y=band_avg["CTR(%)"].round(2),
                    marker_color=[BLUE if b == "1~5위" else BLUE_DIM
                                  for b in band_avg["순위구간"]],
                    marker_line_width=0,
                ))
                fig.add_trace(go.Bar(
                    name="평균 CVR(%)",
                    x=band_avg["순위구간"],
                    y=band_avg["CVR(%)"].round(2),
                    marker_color=[GREEN if b == "1~5위" else GREEN_DIM
                                  for b in band_avg["순위구간"]],
                    marker_line_width=0,
                ))
                fig.update_traces(marker_cornerradius=4)
                fig.update_layout(**base_layout(
                    showlegend=True,
                    legend=dict(orientation="h", x=0.5, xanchor="center",
                                y=1.14, yanchor="top", font=dict(size=10)),
                    margin=dict(l=10, r=10, t=44, b=10),
                    barmode="group",
                    yaxis=dict(title="평균 비율 (%)", gridcolor=GRID_COLOR,
                               zeroline=False, range=[0, 11]),
                ))
                top_ctr = band_avg.loc[band_avg["순위구간"] == "1~5위", "CTR(%)"].values[0]
                bot_ctr = band_avg.loc[band_avg["순위구간"] == "46위+", "CTR(%)"].values[0]
                ratio = top_ctr / bot_ctr if bot_ctr > 0 else 0
                render_chart(
                    "순위 구간별 CTR·CVR 평균 비교",
                    "순위를 5개 구간으로 묶어 평균 CTR·CVR 비교",
                    "관점 5 · 구간별 평균",
                    fig,
                    summary=(
                        f"1~5위 구간 CTR 평균 <strong>{top_ctr:.1f}%</strong>는 "
                        f"46위+ 구간 <strong>{bot_ctr:.1f}%</strong>의 약 "
                        f"<strong>{ratio:.1f}배</strong>예요. "
                        "순위가 올라갈수록 CTR·CVR 모두 계단식으로 상승합니다."
                    ),
                )

            # ── 관점 6: 트리플 황금 구간 타임라인 ──
            elif view_key == "관점 6":
                is_gold = (
                    (df["순위"] <= 10) &
                    (df["CTR(%)"] >= 8) &
                    (df["CVR(%)"] >= 8)
                )
                gold_ctr  = df["CTR(%)"].where(is_gold)
                other_ctr = df["CTR(%)"].where(~is_gold)

                fig = go.Figure()
                fig.add_trace(go.Bar(
                    name="일반 구간",
                    x=date_labels,
                    y=other_ctr,
                    marker_color=BLUE_DIM,
                    marker_line_width=0,
                ))
                fig.add_trace(go.Bar(
                    name="트리플 황금 구간",
                    x=date_labels,
                    y=gold_ctr,
                    marker_color=GOLD_HL,
                    marker_line_width=0,
                ))
                fig.update_traces(marker_cornerradius=2)
                fig.update_layout(**base_layout(
                    showlegend=True,
                    legend=dict(orientation="h", x=0.5, xanchor="center",
                                y=1.14, yanchor="top", font=dict(size=10)),
                    margin=dict(l=10, r=10, t=44, b=10),
                    barmode="overlay",
                    yaxis=dict(title="CTR(%)", gridcolor=GRID_COLOR,
                               zeroline=False, range=[0, 11]),
                    xaxis=dict(showgrid=False, zeroline=False,
                               tickangle=-45, nticks=13),
                ))
                render_chart(
                    "CTR·CVR 동시 고점 '황금 구간'은?",
                    "TOP10 + CTR 8%+ + CVR 8%+ 동시 만족 주 (주황 막대)",
                    "관점 6 · 트리플 황금 구간",
                    fig,
                    summary=(
                        f"황금 구간은 총 <strong>{n_gold}주</strong>로, "
                        "<strong>4월 말(리뷰이벤트+단가인하)</strong>부터 본격 시작돼 "
                        "이후 거의 매주 유지됩니다. "
                        "그 전 주까지는 CTR·CVR 중 하나가 아직 임계점에 못 미쳤어요."
                    ),
                )

# ── 3줄 요약 ──────────────────────────────────────────────────
top_ctr_val = band_avg.loc[band_avg["순위구간"] == "1~5위", "CTR(%)"].values[0]
bot_ctr_val = band_avg.loc[band_avg["순위구간"] == "46위+", "CTR(%)"].values[0]
ratio_val   = top_ctr_val / bot_ctr_val if bot_ctr_val > 0 else 0

st.markdown(
    f"""
<div class="tl3-wrap">
  <div class="tl3-accent"></div>
  <div class="tl3-inner">
    <div class="tl3-kicker">
      <span class="tl3-badge">3줄 요약</span>
      <span class="tl3-os">심갈량 OS</span>
    </div>
    <div class="tl3-line">
      <span class="tl3-n">1</span>
      <div>
        순위↔CTR 상관계수 <strong>{corr_ctr:.2f}</strong>,
        순위↔CVR 상관계수 <strong>{corr_cvr:.2f}</strong> —
        둘 다 거의 완벽한 음의 상관이에요.
        순위 숫자가 낮아질수록(= 상위로 갈수록) CTR·CVR 모두 함께 올라갑니다.
      </div>
    </div>
    <div class="tl3-line">
      <span class="tl3-n">2</span>
      <div>
        1~5위 구간 평균 CTR은 46위+ 구간의 약 <strong>{ratio_val:.1f}배</strong>예요.
        그러나 <strong>1위 안착 이후엔 CTR·CVR이 수렴</strong>하며,
        이후의 미세 차이는 순위보다 <strong>콘텐츠·가격</strong>이 결정합니다.
      </div>
    </div>
    <div class="tl3-line">
      <span class="tl3-n">3</span>
      <div>
        트리플 황금 구간(TOP10 + CTR·CVR 동시 8%이상)은 총 <strong>{n_gold}주</strong>로,
        <strong>4월 말 리뷰이벤트+단가인하</strong>가 트리거가 됐어요.
        순위·CTR·CVR 세 지표를 동시에 관리해야 황금 구간을 유지할 수 있습니다.
      </div>
    </div>
  </div>
</div>
""",
    unsafe_allow_html=True,
)
