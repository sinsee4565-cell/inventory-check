# 재고점검

매주 월요일 재고 점검 결과(발주 추천 · 품절 경고 · 유통기한 경고 · 단종 재고)를 만듭니다.

- `재고기준.yaml` — 파일 구조와 계산 규칙 (근거: 작업메모 번호)
- `재고점검.py` — `python 재고점검.py 2026-03-09` → `출력/재고점검_<기준일>.xlsx`, `출력/품절안내_<기준일>.md`
- `app.py` — Streamlit 화면: `streamlit run app.py`
- `.claude/skills/재고점검/` — Claude Code 스킬 `/재고점검 <기준일>`

## 필요한 데이터 (저장소에 포함하지 않음)

- `물류관리.xlsx` (품목 · 작업메모 시트)
- `받은파일/<기준일>/` — `WMS_재고현황_로트별_YYYYMMDD.xlsx`, `WMS_수불내역_*_*.csv`, `구매_발주잔량_YYYYMMDD.xlsx`

## 설치

```
pip install pandas openpyxl pyyaml streamlit
```
