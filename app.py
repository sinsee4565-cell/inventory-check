"""재고 점검 화면 — streamlit run app.py

계산은 재고점검.py(재고기준.yaml 기준)를 그대로 쓴다.
받은파일/ · 물류관리.xlsx · 재고기준.yaml 은 읽기만 하고, 결과는 출력/ 에 쓴다.
"""
import contextlib
import io
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

import 재고점검 as 점검

ROOT = Path(__file__).resolve().parent
받은폴더 = ROOT / "받은파일"

st.set_page_config(page_title="재고 점검", page_icon="📦", layout="wide")


# ───────────────────────── 도우미 ─────────────────────────
def 기준일_목록() -> list[date]:
    out = []
    for p in 받은폴더.iterdir() if 받은폴더.exists() else []:
        try:
            if p.is_dir():
                out.append(date.fromisoformat(p.name))
        except ValueError:
            pass
    return sorted(out, reverse=True)


def 받은파일_확인(D: date) -> dict[str, Path | None]:
    폴더 = 받은폴더 / D.isoformat()
    ymd = D.strftime("%Y%m%d")
    찾기 = {
        "재고": f"WMS_재고현황_로트별_{ymd}.xlsx",
        "수불": "WMS_수불내역_*_*.csv",
        "발주잔량": f"구매_발주잔량_{ymd}.xlsx",
    }
    return {k: next(iter(sorted(폴더.glob(v))), None) for k, v in 찾기.items()}


def 입력_서명(D: date) -> tuple:
    """입력이 바뀌면 다시 계산하도록 파일 수정 시각을 모은다."""
    파일들 = [ROOT / "물류관리.xlsx", ROOT / "재고기준.yaml", ROOT / "재고점검.py"]
    for 폴더 in 받은폴더.iterdir():
        if 폴더.is_dir() and 폴더.name <= D.isoformat():
            파일들 += sorted(폴더.glob("*"))
    파일들 += sorted((ROOT / "출력").glob("재고점검_*.xlsx")) if (ROOT / "출력").exists() else []
    return tuple((str(f.relative_to(ROOT)), f.stat().st_mtime_ns) for f in 파일들
                 if f.exists() and f.name != f"재고점검_{D.isoformat()}.xlsx")


@st.cache_data(show_spinner="점검 중…")
def 점검_실행(D: date, 서명: tuple):
    로그 = io.StringIO()
    with contextlib.redirect_stdout(로그):
        결과 = 점검.실행(D)
    결과["로그"] = 로그.getvalue()
    return 결과


def 표시(df: pd.DataFrame) -> pd.DataFrame:
    """날짜 열은 시각 없이 보여 준다."""
    df = df.copy()
    for c in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[c]):
            df[c] = df[c].dt.date
    return df


def 표(df: pd.DataFrame, **kw):
    if df is None or len(df) == 0:
        st.info("해당 없음")
    else:
        st.dataframe(표시(df), hide_index=True, width="stretch", **kw)


# ───────────────────────── 사이드바 ─────────────────────────
st.sidebar.title("📦 재고 점검")
목록 = 기준일_목록()
if not 목록:
    st.sidebar.error("받은파일/ 아래에 기준일 폴더(YYYY-MM-DD)가 없습니다.")
    st.stop()

D = st.sidebar.selectbox("기준일 (받은파일 폴더)", 목록, format_func=lambda d: f"{d.isoformat()} ({'월화수목금토일'[d.weekday()]})")
if D.weekday() != 0:
    st.sidebar.warning(f"{D}는 월요일이 아닙니다.")

st.sidebar.subheader("받은 파일")
확인 = 받은파일_확인(D)
for k, f in 확인.items():
    st.sidebar.markdown(f"{'✅' if f else '❌'} **{k}** — {f.name if f else '없음'}")
빠짐 = [k for k, f in 확인.items() if f is None]

if st.sidebar.button("다시 계산", help="입력 파일이 바뀌면 자동으로 다시 계산합니다. 강제로 다시 돌릴 때만 누르세요."):
    점검_실행.clear()

st.title(f"재고 점검 — {D.isoformat()}")

if 빠짐:
    st.error(f"받은파일/{D.isoformat()}/ 에 {', '.join(빠짐)} 파일이 없어 점검하지 않았습니다.")
    있는것 = sorted(p.name for p in (받은폴더 / D.isoformat()).glob("*"))
    st.write("폴더에 있는 파일:", 있는것 or "없음")
    st.stop()

서명 = 입력_서명(D)
try:
    R = 점검_실행(D, 서명)
except 점검.점검오류 as e:
    st.error(f"중단: {e}")
    st.stop()

# 내려받기
st.sidebar.subheader("내려받기")
엑셀 = Path(R["엑셀"])
안내 = Path(R["안내"])
if 엑셀.exists():
    st.sidebar.download_button("📊 재고점검 엑셀", 엑셀.read_bytes(), file_name=엑셀.name,
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
if 안내.exists():
    st.sidebar.download_button("📝 영업팀 품절 안내(.md)", 안내.read_text(encoding="utf-8"),
                               file_name=안내.name, mime="text/markdown")
st.sidebar.caption("계산 기준: 재고기준.yaml · 받은 파일은 읽기만 합니다.")

# ───────────────────────── 본문 ─────────────────────────
추천, 품절표, 단종 = R["발주추천"], R["품절경고"], R["단종"]
상태별 = R["상태별"]
위험EA = int(R["유통기한"]["폐기위험수량"].fillna(0).sum()) if len(R["유통기한"]) else 0
n = 품절표["경고"].value_counts()

c = st.columns(6)
c[0].metric("발주 추천", f"{len(추천)} 품목", f"{int(추천['추천박스'].sum()):,} 박스", delta_color="off")
c[1].metric("품절", f"{n.get(점검.품절, 0)} 품목")
c[2].metric("입고 전 품절", f"{n.get(점검.입고전품절, 0)} 품목")
c[3].metric("발주해도 품절", f"{n.get(점검.발주해도품절, 0)} 품목")
c[4].metric("폐기 위험", f"{위험EA:,} EA")
c[5].metric("단종 재고", f"{int(단종['가용수량'].sum()):,} EA", f"{len(단종)} 품목", delta_color="off")

if len(R["기준없음"]):
    st.warning(f"**기준 없음 {len(R['기준없음'])}품목** — 품목 시트에 없는 코드라 점검에서 뺐습니다. "
               "«단종 · 기준 없음» 탭에서 품목 시트에 넣을 값을 확인하세요.")

탭 = st.tabs(["요약", "발주 추천", "품절 경고", "유통기한", "단종 · 기준 없음", "지난 기준일 대비", "데이터"])

with 탭[0]:
    st.subheader("이번 주에 할 일")
    for 문장 in R["할일"]:
        st.markdown(f"- {문장[3:] if 문장[:2].rstrip('.').isdigit() else 문장}")
    왼, 오 = st.columns([3, 2])
    with 왼:
        st.subheader("경고별 건수")
        표(R["경고건수"])
    with 오:
        st.subheader("로트 상태")
        표(상태별.reset_index().rename(columns={"index": "상태"}))
        st.subheader("기준")
        표(R["기준정보"])

with 탭[1]:
    왼, 오 = st.columns([3, 1])
    with 오:
        st.subheader("공급사별 합계")
        표(R["공급사합"])
    with 왼:
        st.subheader("발주 추천")
        고른 = st.multiselect("공급사", sorted(추천["공급사"].unique()), placeholder="전체")
        보기 = 추천[추천["공급사"].isin(고른)] if 고른 else 추천
        st.caption(f"{len(보기)} 품목 · {int(보기['추천박스'].sum()):,} 박스 · "
                   "가용 재고 = 출고 가능 재고 + 입고 예정, 재주문점 = 일평균 × (리드타임 + 안전재고 일수)")
        표(보기)

with 탭[2]:
    st.subheader("품절 경고")
    종류 = [점검.품절, 점검.입고전품절, 점검.발주해도품절, 점검.입고지연]
    고른 = st.multiselect("경고", 종류, placeholder="전체", key="품절필터")
    보기 = 품절표[품절표["경고"].isin(고른)] if 고른 else 품절표
    표(보기)
    with st.expander("영업팀에 보낼 문안 미리 보기"):
        if 안내.exists():
            st.markdown(안내.read_text(encoding="utf-8"))

with 탭[3]:
    st.subheader("유통기한 경고 로트")
    종류 = ["유통기한 지남", "출고 기한 지남", "폐기 위험"]
    고른 = st.multiselect("경고", 종류, placeholder="전체", key="유통필터")
    u = R["유통기한"]
    표(u[u["경고"].isin(고른)] if 고른 else u)
    st.subheader("품목별 위험 (폐기 위험 많은 순)")
    표(R["품목별위험"])

with 탭[4]:
    st.subheader("단종 품목 재고 (발주 안 함, 임박 관리만)")
    표(단종)
    st.subheader("기준 없음 (품목 시트에 없는 코드)")
    if len(R["기준없음"]):
        st.caption("받은 파일에 적힌 사실만 보여 줍니다. «넣을값» 열은 물류관리.xlsx 품목 시트에 담당자가 채울 값입니다. "
                   "채운 뒤 «다시 계산»을 누르면 점검에 포함됩니다.")
    표(R["기준없음"])

with 탭[5]:
    st.subheader("지난 기준일 대비")
    st.caption(R["이전설명"])
    b = R["비교"]
    목록형 = b["항목"].isin(["새로 생긴 품절 경고", "풀린 품절 경고", "경고 종류가 바뀐 품목"])
    표(b[~목록형])
    for _, z in b[목록형].iterrows():
        with st.expander(f"{z['항목']} — {z['이번']}품목"):
            st.write(z["변화"] or "없음")

with 탭[6]:
    보기 = st.radio("표", ["로트", "일평균", "점검"], horizontal=True)
    표(R[보기])
    with st.expander("실행 로그"):
        st.code(R["로그"] or "(없음)")
