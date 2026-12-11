"""매주 월요일 재고 점검 — 발주 추천 · 품절 경고 · 유통기한 경고 · 단종 재고.

사용법:  python 재고점검.py 2026-03-02
결과:    출력/재고점검_2026-03-02.xlsx, 출력/품절안내_2026-03-02.md

기준은 재고기준.yaml 을 따른다. 받은파일/ 아래 파일은 읽기만 한다.
"""
import argparse
import math
import re
import sys
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
import yaml

ROOT = Path(__file__).resolve().parent
기준파일 = ROOT / "재고기준.yaml"
품목파일 = ROOT / "물류관리.xlsx"
받은폴더 = ROOT / "받은파일"
출력폴더 = ROOT / "출력"

창일수 = 28                      # R1: 최근 4주
출고가능 = "출고 가능"
출고기한지남 = "출고 기한 지남"
유통기한지남 = "유통기한 지남"


class 점검오류(Exception):
    """입력이 기준과 맞지 않아 결과를 낼 수 없을 때."""


# ───────────────────────── 경로 ─────────────────────────
def 경로채우기(틀: str, D: date) -> str:
    """재고기준.yaml 경로 틀의 {D}, {D:YYYYMMDD} 를 채운다."""
    return 틀.replace("{D:YYYYMMDD}", D.strftime("%Y%m%d")).replace("{D}", D.isoformat())


def 경로틀을_glob으로(틀: str) -> str:
    return re.sub(r"\{[^}]*\}", "*", 틀)


# ───────────────────────── 읽기 ─────────────────────────
def 품목_읽기() -> pd.DataFrame:
    p = pd.read_excel(품목파일, sheet_name="품목", dtype={"품목코드": str})
    p["품목코드"] = p["품목코드"].str.strip().str.upper()
    if p["품목코드"].duplicated().any():
        raise 점검오류(f"품목 시트에 중복 코드: {p.loc[p['품목코드'].duplicated(), '품목코드'].tolist()}")
    return p.set_index("품목코드")


def 유통기한_정규화(v):
    """엑셀 날짜 / 'YYYYMMDD' / 'YYYY.MM.DD' / 'YYYY-MM-DD' / 빈칸 → Timestamp 또는 NaT."""
    if v is None or (isinstance(v, float) and math.isnan(v)) or v is pd.NaT:
        return pd.NaT
    if isinstance(v, str):
        s = v.strip()
        if s == "":
            return pd.NaT
        m = re.fullmatch(r"(\d{4})[.\-/]?(\d{2})[.\-/]?(\d{2})", s)
        if not m:
            raise 점검오류(f"유통기한 형식을 알 수 없음: {v!r}")
        return pd.Timestamp(int(m[1]), int(m[2]), int(m[3]))
    return pd.Timestamp(v).normalize()


def 재고_읽기(D: date, 기준: dict) -> pd.DataFrame:
    경로 = ROOT / 경로채우기(기준["파일"]["재고"]["경로"], D)
    if not 경로.exists():
        raise 점검오류(f"재고 파일이 없음: {경로}")
    r = pd.read_excel(경로, sheet_name=기준["파일"]["재고"]["시트"], dtype=object)
    r["품목코드"] = r["품목코드"].astype(str).str.strip().str.upper()
    나쁜단위 = r[r["단위"] != "EA"]
    if len(나쁜단위):
        raise 점검오류(f"재고 단위가 EA가 아닌 행 {len(나쁜단위)}개")
    r["유통기한"] = r["유통기한"].map(유통기한_정규화)
    r["가용수량"] = r["가용수량"].astype(int)
    # 로케이션을 버리고 로트 단위로 합친다 (같은 로케이션·로트 2행도 실제 분할이므로 더한다)
    return (r.groupby(["품목코드", "로트번호"], as_index=False, dropna=False)
             .agg(품목명=("품목명", "first"), 유통기한=("유통기한", "first"), 유통기한수=("유통기한", "nunique"),
                  가용수량=("가용수량", "sum"), 로케이션수=("로케이션", "nunique")))


def 수불_읽기(D: date, 기준: dict, 점검: list) -> pd.DataFrame:
    """받은파일/<기준일 ≤ D>/ 의 수불 csv 를 모두 합친다.
    기간이 겹치면 날짜마다 가장 최근 폴더의 파일 것만 쓴다(같은 거래가 두 번 세어지지 않게)."""
    파일틀 = Path(기준["파일"]["수불"]["경로"]).name
    파일들 = []
    for 폴더 in sorted(받은폴더.iterdir()):
        try:
            폴더일 = date.fromisoformat(폴더.name)
        except ValueError:
            continue
        if not 폴더.is_dir() or 폴더일 > D:
            continue
        for f in sorted(폴더.glob(경로틀을_glob으로(파일틀))):
            m = re.search(r"_(\d{8})_(\d{8})\.csv$", f.name)
            if not m:
                raise 점검오류(f"수불 파일 이름에서 기간을 읽을 수 없음: {f}")
            파일들.append((폴더일, pd.Timestamp(m[1]), pd.Timestamp(m[2]), f))
    if not 파일들:
        raise 점검오류(f"{D} 이전 폴더에 수불 파일이 없음")

    조각 = []
    for 폴더일, 시작, 끝, f in 파일들:
        s = pd.read_csv(f, dtype=str, encoding="utf-8-sig", keep_default_na=False)
        s["일자"] = pd.to_datetime(s["일자"], format="%Y-%m-%d")
        s["수량"] = s["수량"].astype(int)
        s["품목코드"] = s["품목코드"].str.strip().str.upper()
        밖 = s[(s["일자"] < 시작) | (s["일자"] > 끝)]
        if len(밖):
            점검.append(("수불", f.name, f"파일 이름의 기간 밖 일자 {len(밖)}행"))
        s["_폴더"] = 폴더일
        조각.append(s)
    s = pd.concat(조각, ignore_index=True)
    최신폴더 = s.groupby("일자")["_폴더"].transform("max")
    겹침 = (s["_폴더"] != 최신폴더).sum()
    if 겹침:
        점검.append(("수불", "여러 파일", f"기간이 겹쳐 앞 파일의 {겹침}행을 뺌(최근 파일 우선)"))
    s = s[s["_폴더"] == 최신폴더].drop(columns="_폴더")

    # 검증: 기준일 전날까지 있고, 28일 창이 빠짐없이 덮여야 한다
    전날 = pd.Timestamp(D - timedelta(days=1))
    창시작 = 전날 - pd.Timedelta(days=창일수 - 1)
    if s["일자"].max() < 전날:
        raise 점검오류(f"수불이 {s['일자'].max().date()}까지만 있음 (필요: {전날.date()})")
    덮인날 = set()
    for _, 시작, 끝, _ in 파일들:
        덮인날.update(pd.date_range(시작, 끝))
    빠진날 = [d.date() for d in pd.date_range(창시작, 전날) if d not in 덮인날]
    if 빠진날:
        raise 점검오류(f"최근 28일 중 수불 파일이 없는 날: {빠진날}")
    return s[s["일자"] <= 전날]


# ───────────────────────── 계산 ─────────────────────────
def 일평균_계산(s: pd.DataFrame, D: date) -> pd.DataFrame:
    """R1: 기준일 전날까지 28일의 '출고' 합 ÷ 28.
    첫 출고가 그 28일 안이면 ÷ (첫출고일 ~ 전날 일수)."""
    전날 = pd.Timestamp(D - timedelta(days=1))
    창시작 = 전날 - pd.Timedelta(days=창일수 - 1)
    출고 = s[s["구분"] == "출고"]
    첫출고 = 출고.groupby("품목코드")["일자"].min()
    합 = 출고[출고["일자"] >= 창시작].groupby("품목코드")["수량"].sum()
    out = pd.DataFrame({"첫출고일": 첫출고, "28일출고합": 합}).fillna({"28일출고합": 0})
    out["나눈일수"] = 창일수
    신규 = out["첫출고일"] >= 창시작
    out.loc[신규, "나눈일수"] = (전날 - out.loc[신규, "첫출고일"]).dt.days + 1
    out["일평균"] = out["28일출고합"] / out["나눈일수"]
    out["신규"] = 신규
    return out


def 로트_상태(lots: pd.DataFrame, p: pd.DataFrame, D: date) -> pd.DataFrame:
    """R3: 남은 일수 = 유통기한 - D.
    남은 일수 < 0 → 유통기한 지남 / 남은 일수 < 유통기한(일)/3 → 출고 기한 지남 / 그 밖 → 출고 가능.
    유통기한(일)이 없는 품목은 출고 가능."""
    D_ = pd.Timestamp(D)
    lots = lots.copy()
    lots["유통기한(일)"] = lots["품목코드"].map(p["유통기한(일)"])
    lots["남은일수"] = (lots["유통기한"] - D_).dt.days
    삼분의일 = lots["유통기한(일)"].map(lambda x: math.ceil(x / 3) if pd.notna(x) else None)
    lots["마지막출고가능일"] = lots["유통기한"] - pd.to_timedelta(삼분의일, unit="D")
    관리 = lots["유통기한(일)"].notna()
    lots["상태"] = 출고가능
    lots.loc[관리 & (lots["남은일수"] < lots["유통기한(일)"] / 3), "상태"] = 출고기한지남
    lots.loc[관리 & (lots["남은일수"] < 0), "상태"] = 유통기한지남
    return lots


def 폐기위험_계산(lots: pd.DataFrame, 일평균: pd.Series, D: date) -> pd.DataFrame:
    """R10: 출고 가능 로트를 유통기한 빠른 순으로 일평균만큼 판다고 보고,
    마지막 출고 가능일까지(기준일과 그날 포함) 다 팔지 못하는 수량.
    누적 판매 가능량 = floor(일평균 × 일수) 로 EA 정수를 맞춘다."""
    D_ = pd.Timestamp(D)
    lots = lots.copy()
    lots["판매예상"] = pd.NA
    lots["폐기위험수량"] = pd.NA            # 출고 불가 로트는 정의상 해당 없음 → 빈칸
    lots.loc[lots["상태"] == 출고가능, "폐기위험수량"] = 0
    대상 = lots[(lots["상태"] == 출고가능) & lots["유통기한(일)"].notna()]
    for 코드, g in 대상.sort_values(["유통기한", "로트번호"]).groupby("품목코드", sort=False):
        d = float(일평균.get(코드, 0.0))
        누적판매 = 0
        for i, z in g.iterrows():
            일수 = (z["마지막출고가능일"] - D_).days + 1
            팔수있음 = math.floor(d * 일수 + 1e-9) - 누적판매
            판매 = min(max(팔수있음, 0), int(z["가용수량"]))
            누적판매 += 판매
            lots.at[i, "판매예상"] = 판매
            lots.at[i, "폐기위험수량"] = int(z["가용수량"]) - 판매
    lots["판매예상"] = lots["판매예상"].astype("Int64")
    lots["폐기위험수량"] = lots["폐기위험수량"].astype("Int64")
    lots["_위험"] = lots["폐기위험수량"].fillna(0).astype(int)   # 합계·비교용
    return lots


# ───────────────────────── 품절 경고 ─────────────────────────
품절 = "품절"
입고전품절 = "입고 전 품절"
발주해도품절 = "발주해도 품절"
입고지연 = "입고 지연"


def 발주잔량_읽기(D: date, 기준: dict, p: pd.DataFrame, 점검: list) -> tuple[pd.DataFrame, pd.DataFrame]:
    """품목별 입고 예정 EA(= Σ 잔량(박스) × 입수)와 가장 빠른 입고예정일.
    두 번째 값: 품목 시트에 없는 코드의 발주잔량 행 (기준 없음 보고용)."""
    설정 = 기준["파일"]["발주잔량"]
    경로 = ROOT / 경로채우기(설정["경로"], D)
    if not 경로.exists():
        raise 점검오류(f"발주잔량 파일이 없음: {경로}")
    o = pd.read_excel(경로, sheet_name=설정["시트"], dtype={"품목코드": str, "발주번호": str})
    o["품목코드"] = o["품목코드"].str.strip().str.upper()
    o["입고예정일"] = o["입고예정일"].map(유통기한_정규화)
    틀림 = o[o["잔량(박스)"] != o["발주수량(박스)"] - o["입고수량(박스)"]]
    if len(틀림):
        점검.append(("발주잔량", "잔량(박스)", f"발주수량-입고수량과 다른 행: {틀림['발주번호'].tolist()}"))
    없음 = sorted(set(o["품목코드"]) - set(p.index))
    if 없음:
        점검.append(("발주잔량", "품목코드", f"품목 시트에 없는 코드 {len(없음)}개 → 계산에서 뺌: {없음}"))
    미등록 = o[~o["품목코드"].isin(p.index)].copy()
    o = o[o["품목코드"].isin(p.index) & (o["잔량(박스)"] > 0)].copy()
    o["잔량EA"] = o["잔량(박스)"] * o["품목코드"].map(p["입수(EA/박스)"])
    return (o.groupby("품목코드").agg(입고예정EA=("잔량EA", "sum"), 입고예정일=("입고예정일", "min"),
                                     발주건수=("발주번호", "size")), 미등록)


def 품절경고_계산(lots: pd.DataFrame, p: pd.DataFrame, avg: pd.DataFrame,
                  발주: pd.DataFrame, D: date) -> pd.DataFrame:
    """판매 중이고 일평균 > 0 인 품목만.
    품절 예상일 = D + floor(출고가능재고 ÷ 일평균) — 일평균 = 출고합 ÷ 나눈일수 이므로 정수 연산으로 정확히 계산.
    품절: 출고가능재고 = 0
    입고 전 품절: 발주잔량 있음 AND 품절예상일 < 가장 빠른 입고예정일
    발주해도 품절: 발주잔량 없음 AND 출고가능재고 ÷ 일평균 < 리드타임"""
    D_ = pd.Timestamp(D)
    재고 = lots[lots["상태"] == 출고가능].groupby("품목코드")["가용수량"].sum()
    t = (p[p["상태"] == "판매"][["품목명", "공급사", "보관", "리드타임(일)", "입수(EA/박스)"]]
         .join(avg[["28일출고합", "나눈일수", "일평균"]], how="inner"))
    t = t[t["28일출고합"] > 0].copy()
    t["출고가능재고"] = 재고.reindex(t.index).fillna(0).astype(int)
    t = t.join(발주[["입고예정EA", "입고예정일"]])
    t["입고예정EA"] = t["입고예정EA"].fillna(0).astype(int)

    합 = t["28일출고합"].astype(int)
    일수 = t["나눈일수"].astype(int)
    t["버티는일수"] = (t["출고가능재고"] * 일수) // 합                    # floor(재고 ÷ 일평균)
    t["품절예상일"] = D_ + pd.to_timedelta(t["버티는일수"], unit="D")
    발주있음 = t["입고예정EA"] > 0
    리드타임미만 = t["출고가능재고"] * 일수 < t["리드타임(일)"].astype(int) * 합   # 재고 ÷ 일평균 < 리드타임

    t["경고"] = ""
    t.loc[~발주있음 & 리드타임미만, "경고"] = 발주해도품절
    t.loc[발주있음 & (t["품절예상일"] < t["입고예정일"]), "경고"] = 입고전품절
    t.loc[t["출고가능재고"] == 0, "경고"] = 품절
    t["재고없는일수"] = (t["입고예정일"] - t["품절예상일"]).dt.days.where(t["경고"] == 입고전품절)
    t["가장빠른입고가능일"] = (D_ + pd.to_timedelta(t["리드타임(일)"], unit="D")).where(~발주있음)
    지연 = 발주있음 & (t["입고예정일"] < D_)
    t.loc[(t["경고"] == "") & 지연, "경고"] = 입고지연      # 다른 경고가 없을 때만
    t["지연일수"] = (D_ - t["입고예정일"]).dt.days.where(지연)
    t["비고"] = ""
    t.loc[지연, "비고"] = "입고예정일 지남(입고 지연)"
    t["일평균"] = t["일평균"].round(2)

    순서 = {품절: 0, 입고전품절: 1, 발주해도품절: 2, 입고지연: 3}
    t = t[t["경고"] != ""].assign(_순=lambda x: x["경고"].map(순서))
    t = t.sort_values(["_순", "품절예상일", "공급사"]).drop(columns="_순")
    return t.reset_index().rename(columns={"index": "품목코드"})[
        ["경고", "품목코드", "품목명", "공급사", "보관", "일평균", "출고가능재고", "품절예상일",
         "입고예정EA", "입고예정일", "지연일수", "재고없는일수", "리드타임(일)", "가장빠른입고가능일", "비고"]]


def 날짜(v) -> str:
    if pd.isna(v):
        return "-"
    v = pd.Timestamp(v)
    return f"{v.month}/{v.day}({'월화수목금토일'[v.weekday()]})"


def 품절안내_작성(t: pd.DataFrame, D: date) -> str:
    """영업팀에 보낼 문안 (마크다운)."""
    n = t["경고"].value_counts()
    줄 = [
        f"# 품절 안내 ({D.year}년 {D.month}월 {D.day}일 기준)",
        "",
        "영업팀 안녕하세요, 물류팀입니다.",
        "이번 주 재고와 입고 일정을 확인한 결과, 아래 품목은 이미 품절되었거나 곧 품절될 것으로 보입니다.",
        "고객사 안내와 대체 상품 제안에 참고해 주세요.",
        "",
        f"- 지금 품절: **{n.get(품절, 0)}개 품목**",
        f"- 다음 입고 전에 품절 예상: **{n.get(입고전품절, 0)}개 품목**",
        f"- 입고 일정이 없고, 지금 발주해도 입고 전에 품절 예상: **{n.get(발주해도품절, 0)}개 품목**",
        f"- 입고 예정일이 지났는데 아직 들어오지 않음(입고 지연): **{int((t['비고'] != '').sum())}개 품목**"
        f" (위 품절 품목과 겹치는 것 포함)",
        "",
        "> 품절 예상일은 최근 4주 평균 출고량으로 계산한 예상치입니다. 주문이 몰리면 더 빨라질 수 있습니다.",
        "",
    ]

    def 품목(z):
        return f"{z['품목명']} ({z['품목코드']})"

    a = t[t["경고"] == 품절]
    if len(a):
        줄 += ["## 1. 지금 품절", "", "| 품목 | 공급사 | 다음 입고 예정 |", "|---|---|---|"]
        for _, z in a.iterrows():
            입고 = 날짜(z["입고예정일"]) if z["입고예정EA"] > 0 else "일정 없음"
            if z["비고"]:
                입고 += " (예정일 지남, 확인 중)"
            줄.append(f"| {품목(z)} | {z['공급사']} | {입고} |")
        줄.append("")
    b = t[t["경고"] == 입고전품절]
    if len(b):
        줄 += ["## 2. 다음 입고 전에 품절 예상", "",
               "| 품목 | 공급사 | 품절 예상일 | 입고 예정일 | 재고 없는 기간 |", "|---|---|---|---|---|"]
        for _, z in b.iterrows():
            줄.append(f"| {품목(z)} | {z['공급사']} | {날짜(z['품절예상일'])} | {날짜(z['입고예정일'])} "
                     f"| 약 {int(z['재고없는일수'])}일 |")
        줄.append("")
    c = t[t["경고"] == 발주해도품절]
    if len(c):
        줄 += ["## 3. 지금 발주해도 입고 전에 품절 예상", "",
               "| 품목 | 공급사 | 품절 예상일 | 가장 빠른 입고 가능일 |", "|---|---|---|---|"]
        for _, z in c.iterrows():
            줄.append(f"| {품목(z)} | {z['공급사']} | {날짜(z['품절예상일'])} | {날짜(z['가장빠른입고가능일'])} |")
        줄.append("")
    e = t[t["비고"] != ""].sort_values(["입고예정일", "공급사", "품목코드"])
    if len(e):
        줄 += ["## 4. 입고 지연", "",
               "입고 예정일이 지났는데 아직 들어오지 않은 품목입니다. 공급사에 입고 일정을 확인하고 있습니다.", "",
               "| 품목 | 공급사 | 입고 예정일 | 지연 | 지금 재고 |", "|---|---|---|---|---|"]
        for _, z in e.iterrows():
            지금 = "품절" if z["출고가능재고"] == 0 else f"있음 ({날짜(z['품절예상일'])} 품절 예상)"
            줄.append(f"| {품목(z)} | {z['공급사']} | {날짜(z['입고예정일'])} | {int(z['지연일수'])}일 | {지금} |")
        줄.append("")
    줄 += ["문의는 물류팀으로 주세요. 감사합니다.", ""]
    return "\n".join(줄)


# ───────────────────────── 발주 추천 ─────────────────────────
def 안전일수(보관: str) -> int:
    return 3 if 보관 == "냉장" else 7     # R2 (메모4)


def 발주추천_계산(lots: pd.DataFrame, p: pd.DataFrame, avg: pd.DataFrame,
                  발주: pd.DataFrame) -> pd.DataFrame:
    """판매 중이고 일평균 > 0 인 품목만 (단종은 발주하지 않음).
    가용재고 = 출고가능재고 + 입고예정EA
    재주문점 = d × (L + 안전일수);  가용재고 < 재주문점 이면 발주
    목표재고 = d × (L + 안전일수 + 7)
    추천박스 = max(ceil((목표재고 - 가용재고) ÷ 입수), 최소발주)
    d = 출고합 ÷ 나눈일수 이므로 비교·올림은 정수 연산으로 한다."""
    재고 = lots[lots["상태"] == 출고가능].groupby("품목코드")["가용수량"].sum()
    t = (p[p["상태"] == "판매"][["품목명", "공급사", "보관", "리드타임(일)", "입수(EA/박스)", "최소발주(박스)"]]
         .join(avg[["28일출고합", "나눈일수", "일평균"]], how="inner"))
    t = t[t["28일출고합"] > 0].copy()
    t["출고가능재고"] = 재고.reindex(t.index).fillna(0).astype(int)
    t["입고예정EA"] = 발주["입고예정EA"].reindex(t.index).fillna(0).astype(int)
    t["가용재고"] = t["출고가능재고"] + t["입고예정EA"]
    t["안전일수"] = t["보관"].map(안전일수)

    합 = t["28일출고합"].astype(int)
    일수 = t["나눈일수"].astype(int)
    L = t["리드타임(일)"].astype(int)
    입수 = t["입수(EA/박스)"].astype(int)
    t["재주문점"] = t["일평균"] * (L + t["안전일수"])
    t["목표재고"] = t["일평균"] * (L + t["안전일수"] + 7)
    발주함 = t["가용재고"] * 일수 < 합 * (L + t["안전일수"])                 # 가용 < 재주문점
    부족분자 = 합 * (L + t["안전일수"] + 7) - t["가용재고"] * 일수          # (목표 - 가용) × 일수
    계산박스 = -(-부족분자 // (일수 * 입수))                                  # ceil
    t = t[발주함].copy()
    t["계산박스"] = 계산박스[발주함].astype(int)
    t["추천박스"] = t[["계산박스", "최소발주(박스)"]].max(axis=1).astype(int)
    t["추천EA"] = t["추천박스"] * t["입수(EA/박스)"]
    t["최소발주적용"] = t["추천박스"] > t["계산박스"]
    for c in ["일평균", "재주문점", "목표재고"]:
        t[c] = t[c].round(1)
    t = t.reset_index().rename(columns={"index": "품목코드"}).sort_values(["공급사", "품목코드"])
    return t[["공급사", "품목코드", "품목명", "보관", "일평균", "출고가능재고", "입고예정EA", "가용재고",
              "리드타임(일)", "안전일수", "재주문점", "목표재고", "입수(EA/박스)", "최소발주(박스)",
              "계산박스", "추천박스", "추천EA", "최소발주적용"]]


def 공급사별_합계(추천: pd.DataFrame) -> pd.DataFrame:
    g = (추천.groupby("공급사").agg(품목수=("품목코드", "size"), 추천박스=("추천박스", "sum"),
                                  추천EA=("추천EA", "sum"))
         .sort_values("추천박스", ascending=False).reset_index())
    합계 = pd.DataFrame([{"공급사": "합계", "품목수": g["품목수"].sum(),
                         "추천박스": g["추천박스"].sum(), "추천EA": g["추천EA"].sum()}])
    return pd.concat([g, 합계], ignore_index=True)


def 단종재고_계산(lots: pd.DataFrame, p: pd.DataFrame) -> pd.DataFrame:
    l = lots[lots["품목코드"].map(p["상태"]) == "단종"]
    if l.empty:
        return pd.DataFrame(columns=["품목코드", "품목명", "로트수", "가용수량", "출고가능", "출고불가",
                                     "폐기위험", "가장빠른유통기한", "박스환산"])
    g = l.groupby("품목코드").agg(
        로트수=("로트번호", "size"), 가용수량=("가용수량", "sum"),
        출고가능=("가용수량", lambda x: x[l.loc[x.index, "상태"] == 출고가능].sum()),
        폐기위험=("_위험", "sum"), 가장빠른유통기한=("유통기한", "min"))
    g["출고불가"] = g["가용수량"] - g["출고가능"]
    g["품목명"] = g.index.map(p["품목명"])
    g["박스환산"] = (g["가용수량"] / g.index.map(p["입수(EA/박스)"])).round(1)
    g = g.sort_values("가용수량", ascending=False).reset_index().rename(columns={"index": "품목코드"})
    return g[["품목코드", "품목명", "로트수", "가용수량", "출고가능", "출고불가", "폐기위험",
              "가장빠른유통기한", "박스환산"]]


def 할일_문장(추천, 공급사합, 품절수, 품절표, lots, p) -> list[str]:
    공 = 공급사합[공급사합["공급사"] != "합계"]
    최다 = 공.iloc[0] if len(공) else None
    문1 = (f"1. 발주: 가용 재고가 재주문점보다 적은 {len(추천)}개 품목을 공급사 {len(공)}곳에 "
           f"모두 {int(추천['추천박스'].sum()):,}박스 발주하세요"
           + (f" (가장 많은 곳은 {최다['공급사']} {int(최다['추천박스']):,}박스)." if 최다 is not None else "."))
    지연공급사 = 품절표.loc[품절표["비고"] != "", "공급사"].nunique()
    지연품목 = int((품절표["비고"] != "").sum())
    문2 = (f"2. 품절: 영업팀에 품절 안내를 보내고(지금 품절 {품절수[품절]}, 입고 전 품절 {품절수[입고전품절]}, "
           f"발주해도 품절 {품절수[발주해도품절]}개 품목), 입고 예정일이 지난 {지연품목}개 품목은 "
           f"공급사 {지연공급사}곳에 입고 일정을 확인하세요.")
    불가 = lots[lots["상태"] != 출고가능]
    위험 = lots.groupby("품목코드")["_위험"].sum().sort_values(ascending=False)
    상위 = [f"{c} {p.loc[c, '품목명']} {int(v):,} EA" for c, v in 위험.head(2).items() if v > 0]
    문3 = (f"3. 유통기한: 출고 기한이 지났거나 유통기한이 지난 로트 {len(불가)}개({int(불가['가용수량'].sum()):,} EA)는 "
           f"출고에서 빼서 폐기·반품을 처리하고, 기한 안에 다 팔지 못할 폐기 위험 {int(lots['_위험'].sum()):,} EA"
           + (f"(많은 순: {', '.join(상위)})" if 상위 else "") + "는 판촉이나 이동을 검토하세요.")
    return [문1, 문2, 문3]


# ───────────────────────── 기준 없음 · 지난 기준일 대비 ─────────────────────────
품목시트_넣을값 = ["카테고리", "보관", "공급사", "리드타임(일)", "입수(EA/박스)", "최소발주(박스)", "유통기한(일)", "상태"]


def 기준없음_표(재고: pd.DataFrame, 발주: pd.DataFrame, 수불: pd.DataFrame) -> pd.DataFrame:
    """품목 시트에 없는 코드. 받은 파일에 적힌 사실만 옮기고, 품목 시트에 넣을 값은 비워 둔다(추측하지 않음)."""
    코드 = sorted(set(재고["품목코드"]) | set(발주["품목코드"]) | set(수불["품목코드"]))
    행 = []
    for c in 코드:
        r, o, s = 재고[재고["품목코드"] == c], 발주[발주["품목코드"] == c], 수불[수불["품목코드"] == c]
        행.append({
            "품목코드": c,
            "나온 파일": ", ".join(n for n, x in (("재고", r), ("발주잔량", o), ("수불", s)) if len(x)),
            "품목명(재고)": r["품목명"].iloc[0] if len(r) else "",
            "재고 EA": int(r["가용수량"].sum()) if len(r) else 0,
            "로트수": len(r),
            "공급사(발주잔량)": ", ".join(sorted(o["공급사"].astype(str).unique())) if len(o) else "",
            "발주번호": ", ".join(o["발주번호"].astype(str)) if len(o) else "",
            "잔량(박스)": int(o["잔량(박스)"].sum()) if len(o) else 0,
            "발주일": o["발주일"].min() if len(o) else pd.NaT,
            "입고예정일": o["입고예정일"].min() if len(o) else pd.NaT,
            "28일 출고 EA": int(s.loc[s["구분"] == "출고", "수량"].sum()) if len(s) else 0,
            **{f"넣을값: {k}": "" for k in 품목시트_넣을값},
        })
    return pd.DataFrame(행)


def 이전_결과_찾기(D: date) -> tuple[date, Path] | None:
    후보 = []
    for f in 출력폴더.glob("재고점검_*.xlsx"):
        try:
            d = date.fromisoformat(f.stem.split("_", 1)[1])
        except ValueError:
            continue
        if d < D:
            후보.append((d, f))
    return max(후보) if 후보 else None


def 지난주_비교(D, 추천, 공급사합, 품절표, 경고, lots, 단종) -> tuple[pd.DataFrame, str]:
    """출력/ 에서 기준일보다 앞선 가장 최근 결과와 비교한다."""
    열 = ["구분", "항목", "지난", "이번", "변화"]
    이전 = 이전_결과_찾기(D)
    if 이전 is None:
        return pd.DataFrame([("-", "비교할 지난 결과 없음", "", "", "")], columns=열), "비교할 지난 결과 없음"
    d0, f0 = 이전
    시트 = pd.read_excel(f0, sheet_name=None)
    행 = []

    def 수(a, b, 구분, 항목):
        행.append((구분, 항목, a, b, f"{b - a:+,}" if isinstance(a, (int, float)) else ""))

    if "발주추천" in 시트:
        r0 = 시트["발주추천"].dropna(subset=["품목코드"])
        수(len(r0), len(추천), "발주", "발주 추천 품목")
        수(int(r0["추천박스"].sum()), int(추천["추천박스"].sum()), "발주", "추천 박스 합계")
        b0 = r0.groupby("공급사")["추천박스"].sum()
        b1 = 추천.groupby("공급사")["추천박스"].sum()
        for g in sorted(set(b0.index) | set(b1.index)):
            a, b = int(b0.get(g, 0)), int(b1.get(g, 0))
            if a != b:
                수(a, b, "발주", f"공급사 {g} 박스")
    if "품절경고" in 시트:
        w0 = 시트["품절경고"]
        for k in [품절, 입고전품절, 발주해도품절, 입고지연]:
            수(int((w0["경고"] == k).sum()), int((품절표["경고"] == k).sum()), "품절", k)
        m0 = dict(zip(w0["품목코드"], w0["경고"]))
        m1 = dict(zip(품절표["품목코드"], 품절표["경고"]))
        새로 = [f"{c}({m1[c]})" for c in m1 if c not in m0]
        풀림 = [f"{c}({m0[c]})" for c in m0 if c not in m1]
        바뀜 = [f"{c}({m0[c]}→{m1[c]})" for c in m1 if c in m0 and m0[c] != m1[c]]
        for 항목, v in (("새로 생긴 품절 경고", 새로), ("풀린 품절 경고", 풀림), ("경고 종류가 바뀐 품목", 바뀜)):
            행.append(("품절", 항목, "", len(v), ", ".join(v)))
    if "유통기한" in 시트:
        u0 = 시트["유통기한"]
        for k in [유통기한지남, 출고기한지남, "폐기 위험"]:
            수(int((u0["경고"] == k).sum()), int((경고["경고"] == k).sum()), "유통기한", f"{k} 로트")
        if "폐기위험수량" in u0:
            수(int(u0["폐기위험수량"].fillna(0).sum()), int(lots["_위험"].sum()), "유통기한", "폐기 위험 EA")
    return pd.DataFrame(행, columns=열), f"{d0.isoformat()} 결과({f0.name})와 비교"


# ───────────────────────── 실행 ─────────────────────────
def 실행(D: date) -> dict:
    기준 = yaml.safe_load(기준파일.read_text(encoding="utf-8"))
    점검: list[tuple[str, str, str]] = []

    p = 품목_읽기()
    s = 수불_읽기(D, 기준, 점검)
    lots = 재고_읽기(D, 기준)

    for 이름, 코드들 in (("재고", lots["품목코드"]), ("수불", s["품목코드"])):
        없음 = sorted(set(코드들) - set(p.index))
        if 없음:
            점검.append((이름, "품목코드", f"품목 시트에 없는 코드 {len(없음)}개 → 계산에서 뺌: {없음}"))
    미등록재고 = lots[~lots["품목코드"].isin(p.index)].copy()
    미등록수불 = s[~s["품목코드"].isin(p.index)]
    lots = lots[lots["품목코드"].isin(p.index)]
    여러기한 = lots[lots["유통기한수"] > 1]
    if len(여러기한):
        점검.append(("재고", "유통기한", f"한 로트에 유통기한이 둘 이상: {여러기한['로트번호'].tolist()}"))
    빈기한 = lots[lots["유통기한"].isna() & lots["품목코드"].map(p["유통기한(일)"]).notna()]
    if len(빈기한):
        점검.append(("재고", "유통기한", f"유통기한 관리 품목인데 유통기한이 빈 로트 {len(빈기한)}개 → 출고 가능으로 둠"))

    avg = 일평균_계산(s, D)
    lots = 로트_상태(lots, p, D)
    lots = 폐기위험_계산(lots, avg["일평균"], D)
    발주, 미등록발주 = 발주잔량_읽기(D, 기준, p, 점검)
    기준없음 = 기준없음_표(미등록재고, 미등록발주, 미등록수불)
    품절표 = 품절경고_계산(lots, p, avg, 발주, D)
    품절수 = 품절표["경고"].value_counts().reindex([품절, 입고전품절, 발주해도품절, 입고지연]).fillna(0).astype(int)

    lots["품목명"] = lots["품목코드"].map(p["품목명"])
    lots["보관"] = lots["품목코드"].map(p["보관"])
    lots["품목상태"] = lots["품목코드"].map(p["상태"])
    lots["일평균"] = lots["품목코드"].map(avg["일평균"]).fillna(0).round(2)
    lots["경고"] = lots["상태"].where(lots["상태"] != 출고가능, "")
    lots.loc[lots["_위험"] > 0, "경고"] = "폐기 위험"

    로트열 = ["품목코드", "품목명", "보관", "품목상태", "로트번호", "유통기한", "유통기한(일)", "남은일수",
             "마지막출고가능일", "상태", "가용수량", "일평균", "판매예상", "폐기위험수량", "경고"]
    전체 = lots.sort_values(["품목코드", "유통기한", "로트번호"])[로트열]
    경고순서 = {유통기한지남: 0, 출고기한지남: 1, "폐기 위험": 2}
    경고 = (전체[전체["경고"] != ""]
            .assign(_순=lambda x: x["경고"].map(경고순서))
            .sort_values(["_순", "남은일수", "품목코드"]).drop(columns="_순"))
    경고 = 경고.rename(columns={"가용수량": "수량"})
    경고 = 경고[["경고", "품목코드", "품목명", "보관", "품목상태", "로트번호", "유통기한", "남은일수",
               "마지막출고가능일", "수량", "일평균", "판매예상", "폐기위험수량"]]

    품목별 = (lots.groupby("품목코드")
              .agg(폐기위험수량=("_위험", "sum"),
                   출고불가수량=("가용수량", lambda x: x[lots.loc[x.index, "상태"] != 출고가능].sum()),
                   가용수량=("가용수량", "sum"))
              .join(p[["품목명", "보관", "상태", "입수(EA/박스)"]])
              .join(avg[["일평균", "나눈일수", "신규"]]))
    품목별["일평균"] = 품목별["일평균"].fillna(0).round(2)
    품목별["폐기위험(박스)"] = (품목별["폐기위험수량"] / 품목별["입수(EA/박스)"]).round(1)
    품목별 = 품목별[(품목별["폐기위험수량"] > 0) | (품목별["출고불가수량"] > 0)]
    품목별 = 품목별.sort_values(["폐기위험수량", "출고불가수량"], ascending=False).reset_index()
    품목별 = 품목별[["품목코드", "품목명", "보관", "상태", "가용수량", "출고불가수량", "폐기위험수량",
                 "폐기위험(박스)", "일평균", "나눈일수", "신규"]]

    상태별 = lots.groupby("상태").agg(로트수=("로트번호", "size"), 수량=("가용수량", "sum"))
    상태별 = 상태별.reindex([출고가능, 출고기한지남, 유통기한지남]).fillna(0).astype(int)

    추천 = 발주추천_계산(lots, p, avg, 발주)
    공급사합 = 공급사별_합계(추천)
    단종 = 단종재고_계산(lots, p)
    할일 = 할일_문장(추천, 공급사합, 품절수, 품절표, lots, p)

    경고건수 = pd.DataFrame(
        [("발주", "발주 추천", len(추천), "품목", f"{int(추천['추천박스'].sum()):,}박스"),
         *[("품절", k, int(v), "품목", "") for k, v in 품절수.items() if k != 입고지연],
         ("품절", f"{입고지연} (다른 경고 없는 품목)", int(품절수[입고지연]), "품목",
          f"지연 품목 전체 {int((품절표['비고'] != '').sum())}개"),
         ("유통기한", 유통기한지남, int(상태별.loc[유통기한지남, "로트수"]), "로트",
          f"{int(상태별.loc[유통기한지남, '수량']):,} EA"),
         ("유통기한", 출고기한지남, int(상태별.loc[출고기한지남, "로트수"]), "로트",
          f"{int(상태별.loc[출고기한지남, '수량']):,} EA"),
         ("유통기한", "폐기 위험", int((lots["_위험"] > 0).sum()), "로트", f"{int(lots['_위험'].sum()):,} EA"),
         ("단종", "단종 재고", len(단종), "품목", f"{int(단종['가용수량'].sum()):,} EA"),
         ("데이터", "기준 없음 (품목 시트에 없는 코드)", len(기준없음), "품목",
          "기준없음 시트 참고 — 점검에서 뺌" if len(기준없음) else "없음"),
         ("데이터", "점검 이상", len(점검), "건", "점검 시트 참고" if 점검 else "이상 없음")],
        columns=["구분", "경고", "건수", "단위", "수량"])
    기준정보 = pd.DataFrame([
        ("기준일", D.isoformat()),
        ("수불 기간", f"{s['일자'].min().date()} ~ {s['일자'].max().date()}"),
        ("일평균 창", f"{(pd.Timestamp(D) - pd.Timedelta(days=창일수)).date()} ~ {D - timedelta(days=1)}"),
        ("출고 가능 로트 / 수량", f"{상태별.loc[출고가능, '로트수']}개 / {상태별.loc[출고가능, '수량']:,} EA"),
        ("기준 파일", 기준파일.name),
    ], columns=["항목", "값"])
    점검표 = pd.DataFrame(점검 or [("-", "-", "이상 없음")], columns=["파일", "항목", "내용"])

    출력폴더.mkdir(exist_ok=True)
    out = 출력폴더 / f"재고점검_{D.isoformat()}.xlsx"
    비교, 이전설명 = 지난주_비교(D, 추천, 공급사합, 품절표, 경고, lots, 단종)
    from openpyxl.styles import Font
    굵게 = Font(bold=True, size=12)
    with pd.ExcelWriter(out, engine="openpyxl", date_format="yyyy-mm-dd",
                        datetime_format="yyyy-mm-dd") as xw:
        # 요약: 블록을 위에서부터 쌓는다
        pd.DataFrame().to_excel(xw, sheet_name="요약")
        ws = xw.sheets["요약"]
        ws.cell(1, 1, f"재고 점검 요약 — {D.isoformat()} (월)").font = Font(bold=True, size=14)
        ws.cell(3, 1, "이번 주에 할 일").font = 굵게
        for i, 문장 in enumerate(할일):
            ws.cell(4 + i, 1, 문장)
        행 = 8
        ws.cell(행, 1, "경고별 건수").font = 굵게
        경고건수.to_excel(xw, sheet_name="요약", startrow=행, index=False)
        행 += len(경고건수) + 3
        ws.cell(행, 1, "단종 품목 재고 (발주 안 함, 임박 관리만)").font = 굵게
        단종.to_excel(xw, sheet_name="요약", startrow=행, index=False)
        행 += len(단종) + 3
        ws.cell(행, 1, "기준").font = 굵게
        기준정보.to_excel(xw, sheet_name="요약", startrow=행, index=False)

        추천.to_excel(xw, sheet_name="발주추천", index=False)
        합계열 = len(추천.columns) + 2
        xw.sheets["발주추천"].cell(1, 합계열 + 1, "공급사별 합계").font = 굵게
        공급사합.to_excel(xw, sheet_name="발주추천", startrow=1, startcol=합계열, index=False)

        품절표.to_excel(xw, sheet_name="품절경고", index=False)
        경고.to_excel(xw, sheet_name="유통기한", index=False)
        품목별.to_excel(xw, sheet_name="품목별 위험", index=False)
        전체.to_excel(xw, sheet_name="로트", index=False)
        avg.reset_index().rename(columns={"index": "품목코드"}).to_excel(xw, sheet_name="일평균", index=False)
        if len(기준없음):
            기준없음.to_excel(xw, sheet_name="기준없음", index=False)
        비교.to_excel(xw, sheet_name="지난 기준일 대비", index=False)
        점검표.to_excel(xw, sheet_name="점검", index=False)

        from openpyxl.utils import get_column_letter
        for ws in xw.book.worksheets:
            for col in ws.columns:
                길이 = max(len(str(c.value)) if c.value is not None else 0 for c in col[1:] or col)
                ws.column_dimensions[col[0].column_letter].width = min(max(8, 길이 * 1.6), 40)
            if ws.title == "요약":
                ws.column_dimensions["A"].width = 14
                continue
            ws.freeze_panes = "A2"
            if ws.title == "발주추천":
                ws.auto_filter.ref = f"A1:{get_column_letter(len(추천.columns))}{len(추천) + 1}"
            else:
                ws.auto_filter.ref = ws.dimensions
    안내 = 출력폴더 / f"품절안내_{D.isoformat()}.md"
    안내.write_text(품절안내_작성(품절표, D), encoding="utf-8")

    # 화면 요약
    print(f"[{D}] 결과: {out.relative_to(ROOT)}")
    for k, row in 상태별.iterrows():
        print(f"  {k:<10} 로트 {row['로트수']:>4}개  {row['수량']:>7,} EA")
    print(f"  폐기 위험  로트 {(lots['_위험'] > 0).sum():>4}개  {int(lots['_위험'].sum()):>7,} EA")
    for k, v in 품절수.items():
        print(f"  {k:<10} 품목 {v:>4}개")
    print(f"  발주 추천  품목 {len(추천):>4}개  {int(추천['추천박스'].sum()):>7,} 박스 (공급사 {len(공급사합) - 1}곳)")
    print(f"  단종 재고  품목 {len(단종):>4}개  {int(단종['가용수량'].sum()):>7,} EA")
    print(f"[{D}] 영업팀 문안: {안내.relative_to(ROOT)}")
    print("이번 주에 할 일")
    for 문장 in 할일:
        print("  " + 문장)
    print("경고별 건수")
    for _, z in 경고건수.iterrows():
        print(f"  {z['구분']} | {z['경고']} | {z['건수']} {z['단위']} | {z['수량']}")
    print("공급사별 발주 합계")
    for _, z in 공급사합.iterrows():
        print(f"  {z['공급사']} | {z['품목수']} 품목 | {z['추천박스']:,} 박스 | {z['추천EA']:,} EA")
    if len(기준없음):
        print(f"[기준 없음] 품목 시트에 없는 코드 {len(기준없음)}개 — 점검에서 뺌 (기준없음 시트)")
        for _, z in 기준없음.iterrows():
            print(f"  {z['품목코드']} {z['품목명(재고)'] or ''} / 나온 파일: {z['나온 파일']}")
    print(f"[지난 기준일 대비] {이전설명}")
    for _, z in 비교.iterrows():
        print(f"  {z['구분']} | {z['항목']} | {z['지난']} → {z['이번']} | {z['변화']}")
    for 파일, 항목, 내용 in 점검:
        print(f"  [점검] {파일} {항목}: {내용}")
    return {   # 화면(app.py)에서 쓰는 결과 — 계산은 위와 같다
        "기준일": D, "엑셀": out, "안내": 안내, "할일": 할일, "경고건수": 경고건수, "기준정보": 기준정보,
        "발주추천": 추천, "공급사합": 공급사합, "품절경고": 품절표, "유통기한": 경고, "품목별위험": 품목별,
        "로트": 전체, "일평균": avg.reset_index().rename(columns={"index": "품목코드"}), "단종": 단종,
        "기준없음": 기준없음, "비교": 비교, "이전설명": 이전설명, "점검": 점검표, "상태별": 상태별,
    }


def main():
    ap = argparse.ArgumentParser(description="재고 점검 (발주 추천·품절·유통기한·단종)")
    ap.add_argument("기준일", help="YYYY-MM-DD (받은파일 폴더 이름, 월요일)")
    a = ap.parse_args()
    try:
        D = date.fromisoformat(a.기준일)
    except ValueError:
        sys.exit(f"기준일 형식이 아님: {a.기준일} (예: 2026-03-02)")
    if D.weekday() != 0:
        print(f"주의: {D}는 월요일이 아님", file=sys.stderr)
    try:
        실행(D)
    except 점검오류 as e:
        sys.exit(f"중단: {e}")


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    main()
