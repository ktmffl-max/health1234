"""14일 루틴 정식 워크북 만들기 — v22 사본 + 14일 초안 시트 (2026-12-13 사용자: "이제 빌더 하자")

    python 도구/14일_정식_만들기.py            # 운동프로그램_14일사이클_v23.xlsx 를 새로 만든다(있으면 멈춤)
    python 도구/14일_정식_만들기.py --force    # 있어도 다시 만든다 — 엑셀에서 직접 고친 게 있으면 사라진다

v22에서 그대로 오는 것: 시작중량_설정 · 증량기록(메인 · 추적 보조 사다리 · 폰 증량 기록 칸이 이어진다) · 배송(복귀_*) ·
분할_* · 간접계수맵 등. 초안(자료/14일루틴_초안.xlsx · 도구/14일초안_만들기.py)에서 오는 것: 14일 일차 시트 · 계획 · 부위별 ·
그립 회전표. v22 사이클_1~10 · 사이클_종목교대는 지우고, v22 사이클_계획 · 세트검산은 값으로 굳혀 '(옛)' 이름으로 남긴다.

한 번 만든 뒤로는 v22 때처럼 이 워크북을 직접 고친다(엑셀 또는 COM) — 이 스크립트를 다시 돌리면 그 편집이 사라진다.
"""
import argparse
import datetime
import shutil
import sys
from pathlib import Path

import win32com.client as w32

sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parent.parent
V22 = ROOT / "운동프로그램_9일사이클_v22.xlsx"
if not V22.exists():
    V22 = ROOT / "이전버전" / "운동프로그램_9일사이클_v22.xlsx"
DRAFT = ROOT / "자료" / "14일루틴_초안.xlsx"
OUT = ROOT / "운동프로그램_14일사이클_v23.xlsx"

START = datetime.date(2026, 12, 14)     # 14일 1사이클 1일차(1주 월) — 사용자 2026-12-13 "응"
FIRST_RUNG = 18                         # v22 4사이클(12/3~12/12)이 17칸 — 그다음 칸부터

# 일차 시트 D열 — 이 이름 줄만 증량표에 잇는다(v22와 같은 칸). 나머지는 숫자(앱 기록 무게 · 2026-12-13)
TRACK = {
    "스쿼트": "=시작중량_설정!$E$7",
    "데드리프트": "=시작중량_설정!$E$8",
    "데드리프트 백오프": "=MAX(20,MROUND(시작중량_설정!$E$8*0.82,1))",
    "벤치프레스": "=시작중량_설정!$E$9",
    "시티드 바벨 밀리터리 프레스": "=시작중량_설정!$E$10",
    "힙 쓰러스트": "=시작중량_설정!$E$16",
    "오버헤드 슈러그(스미스)": "=시작중량_설정!$E$17",
    "인클라인 벤치프레스(바벨)": "=시작중량_설정!$E$22",
    "핵 스쿼트": "=시작중량_설정!$E$23",
}

DROP_TITLE = " — 지금 3일차 등 그대로"     # 초안 때 설명(v22 3일차) — 정식 제목에선 뗀다
BB_OLD = "날개뼈 쓰는 날(2 · 3 · 5 · 8일차)의 활성화 · 한계까지 안 감. 하체 날(1 · 4 · 7)은 뺀다."
BB_NEW = "날개뼈 쓰는 날(2 · 3 · 4 · 9 · 13일차)의 활성화 · 한계까지 안 감. 하체 날(1 · 5 · 8 · 12)은 뺀다."


# v22 웜업 글 속 옛 일차 · 옛 종목 표기 — 14일 일차로(앱 웜업 타이머 값과 같게)
TXT_FIX = [
    ("본세트 무게의 50%(앱이 계산) × 12~15 · 5회 이상 남김. 고정 궤도로",
     "16kg(옛 본세트 32의 50% · 고정 — 본세트는 2026-11-12부터 케이블 플라이 FST-7) × 12~15 · 5회 이상 남김. 고정 궤도로"),
    ("2일차 머신 체스트 프레스 무게의 50%(앱이 계산)", "16kg(옛 2일차 본세트 32의 50% · 고정)"),
    ("(약 2분 · 9일차와 같음)", "(약 2분 · 6일차와 같음)"),
]


def v22_bullet(v, sheet, row):
    t = str(v.Worksheets(sheet).Cells(row, 1).Value2 or "")
    if not t.startswith("·"):
        sys.exit(f"[중단] v22 {sheet} A{row}가 웜업 항목('·')이 아니다: {t[:40]!r} — 행 번호를 다시 볼 것")
    t = t.replace(BB_OLD, BB_NEW).replace("(위 표)", "(앱이 계산)")
    for a, b in TXT_FIX:
        t = t.replace(a, b)
    return t


# 일차마다: 메인 리프트 · 웜업 항목(v22 그 날의 웜업 칸에서 · 행 번호) · 덧붙일 글
# 매핑 = 같은 성격의 v22 날(1 ← 1 · 2 ← 2 · 3 ← 3 · 4 ← 5 · 5 ← 7 · 6 ← 9 · 8 ← 4 · 9 · 13 ← 8 · 10 ← 6 · 11 ← 10 · 12 ← 7)
def warmups(v):
    B = lambda s, r: v22_bullet(v, s, r)
    d8 = B("사이클_4_둔근", 5).split(" . [2026-11-10]")[0]
    return {
        1: ("스쿼트", [B("사이클_1_하체A", r) for r in (13, 14, 15, 16)]),
        2: ("벤치프레스", [B("사이클_2_가슴", r) for r in (13, 14, 15, 16)]),
        3: (None, [B("사이클_3_등", r) for r in (5, 6, 7)]),
        4: ("시티드 바벨 밀리터리 프레스", [B("사이클_5_어깨", r) for r in (10, 11, 12)]),
        5: ("데드리프트", [B("사이클_7_하체B", r) for r in (13, 14, 15)]),
        6: (None, [B("사이클_9_팔", r) for r in (5, 6, 7, 8)]),
        7: (None, []),
        8: (None, [d8 + " → 핵 스쿼트 빈 썰매 × 10(발 반 발 위 · 왼 앞꿈치 쏠림 확인) → 핵 램프 50% × 8 · 75% × 4(앱이 계산).",
                   "· 1 · 2번 아우터 ↔ 이너 본세트 2라운드가 맨 앞(1주 월과 같음) — 앱 예열 1세트는 1번 아우터(그날 첫 고관절)."]),
        9: (None, [B("사이클_8_가슴등", 5),
                   "· 랫풀다운 가볍게 2세트 + 인클라인 바벨 램프 4세트(빈 봉 × 5 → 60% × 5 → 75% × 3 → 90% × 1 · 앱이 계산) — 약 6분.",
                   B("사이클_8_가슴등", 7)]),
        10: (None, [B("사이클_6_이두", 5),
                    "· 앱 예열은 1번 로프 푸쉬다운(그날 첫 팔꿈치) · 5번 시티드 덤벨 오버헤드 익스텐션(늘어난 자세 · 오른 앞 어깨) · "
                    "6번 인클라인 덤벨 컬(늘어난 자세 · 오른 앞 어깨) — 본세트 50% × 6~8 · 12번 넥 익스텐션은 무게 없이 머리만 앞뒤로 × 15씩"
                    "(v22 6일차 예열을 같은 종목에 그대로)."]),
        11: (None, [B("사이클_10_삼각", 5),
                    "· 앱 예열은 1번 원암 케이블 레터럴 레이즈 (부분 반복 0~45°)(그날 첫 어깨) — 본세트 50% × 6~8 · 7번 업라이트 로우(오른 앞 어깨 이력)."]),
        12: (None, [B("사이클_7_하체B", 13), B("사이클_7_하체B", 14).replace("데드 전에", "루마니안 전에")]),
        13: (None, [B("사이클_8_가슴등", 5), "· 랫풀다운 가볍게 2세트 — 약 3분.",
                    B("사이클_8_가슴등", 7).replace("바벨 램프 앞 ", "")]),
        14: (None, []),
    }


def find_row(ws, col, pred, start=1, stop=80):
    for r in range(start, stop):
        if pred(ws.Cells(r, col).Value2):
            return r
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--force", action="store_true")
    a = ap.parse_args()
    if OUT.exists() and not a.force:
        sys.exit(f"[중단] {OUT.name}가 이미 있다 — 엑셀에서 고친 게 있으면 사라지니 --force는 대조한 뒤에만")
    shutil.copyfile(V22, OUT)

    xl = w32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.AskToUpdateLinks = False
    try:
        wb = xl.Workbooks.Open(str(OUT))
        try:
            wb.AutoSaveOn = False
        except Exception:
            pass
        src = xl.Workbooks.Open(str(DRAFT), ReadOnly=True)
        WU = warmups(wb)          # v22 웜업 글은 사본(지우기 전)에서 읽는다

        # 1) v22 계획 · 검산은 값으로 굳혀 남긴다(사이클 시트를 지우면 수식이 #REF!가 된다)
        for old, new in (("세트검산", "세트검산_v22(옛)"), ("사이클_계획", "사이클_계획_v22(옛)")):
            ws = wb.Worksheets(old)
            ur = ws.UsedRange
            ur.Value = ur.Value
            ws.Name = new

        # 2) v22 사이클 시트 · 교대표 · 그립표 지우기
        for ws in [s for s in wb.Worksheets if s.Name.startswith("사이클_")
                   and s.Name not in ("사이클_계획_v22(옛)",)]:
            ws.Delete()

        # 3) 초안 시트를 한 번에 복사(서로 걸린 수식이 이 워크북 안으로 따라온다)
        names = [s.Name for s in src.Worksheets]
        days = [n for n in names if n[:1] == "D" and n[1:3].isdigit()]
        if len(days) != 14:
            sys.exit(f"[중단] 초안 일차 시트가 14개가 아니다: {days}")
        src.Worksheets(tuple(names)).Copy(Before=wb.Worksheets("분할_주간계획"))
        src.Close(False)
        for link in (wb.LinkSources(1) or ()):
            wb.ChangeLink(link, wb.FullName, 1)

        ren = {"14일_계획": "사이클_계획", "부위별_세트": "사이클_부위별"}
        for n in days:
            ren[n] = f"사이클_{int(n[1:3])}_{n[4:]}"
        for o, n_ in ren.items():
            wb.Worksheets(o).Name = n_

        # 4) 일차 시트 다듬기
        for n in days:
            i = int(n[1:3])
            ws = wb.Worksheets(ren[n])
            hdr = find_row(ws, 1, lambda v: v == "#")
            tot = find_row(ws, 4, lambda v: v == "세트 합계", hdr)
            cols = {ws.Cells(hdr, c).Value2: c for c in range(1, 20) if ws.Cells(hdr, c).Value2}
            cJ, cP = cols["14일 초안 메모"], cols["v22 메모(그대로)"]
            for r in range(hdr + 1, tot):
                if not ws.Cells(r, 2).Value2:
                    continue
                j = str(ws.Cells(r, cJ).Value2 or "").replace("[14일 초안]", "[14일 루틴]").strip()
                p = str(ws.Cells(r, cP).Value2 or "").strip()
                ws.Cells(r, cJ).Value2 = " || ".join(x for x in (j, p) if x)
                f = TRACK.get(ws.Cells(r, 2).Value2)
                if f:
                    ws.Cells(r, 4).Formula = f
            ws.Cells(hdr, cJ).Value2 = "메모"
            ws.Columns(cP).Delete()

            # 아래 해설 — 초안 A3 설명 + 범례(앱 '구성 근거')
            desc = str(ws.Range("A3").Value2 or "").strip()
            foot = find_row(ws, 1, lambda v: isinstance(v, str) and v.startswith("노란 줄"), tot)
            ws.Cells(foot, 1).Value2 = "[이 날 구성 — 14일 루틴 (2026-12-14~)]"
            ws.Cells(foot, 1).Font.Bold = True
            ws.Cells(foot + 1, 1).Value2 = "· " + desc
            ws.Cells(foot + 2, 1).Value2 = ("· 노란 줄 = v22에서 새로 넣었거나 바꾼 줄(메모 맨 앞 [14일 루틴]에 이유) · "
                                            "종목 분 = 세트 × (수행 + 휴식) + 드롭, v22와 같은 식.")

            # 위쪽 — 부제 · 메인 · 웜업 · '운동 구성'
            main_, bul = WU[i]
            lines = [None, None]                       # 2행 부제(아래에서 수식) · 3행 빈칸
            if main_:
                lines += ["메인: " + main_, None]
            if bul:
                lines += ["웜업 (세트 카운트 제외)"] + bul + [None]
            lines += ["운동 구성"]
            ws.Range("A2:A4").ClearContents()
            need = len(lines) - (hdr - 2)
            if need > 0:
                ws.Rows(f"{hdr}:{hdr + need - 1}").Insert()
            hdr += max(need, 0)
            tot += max(need, 0)
            for k, t in enumerate(lines):
                if t:
                    c = ws.Cells(2 + k, 1)
                    c.Value2 = t
                    c.Font.Bold = not t.startswith("·")
                    c.WrapText = False
            wd = ws.Range("A1").Value2.split("·")[1].split("—")[0].strip()   # '1주 월'
            ws.Cells(2, 1).Formula = f'="{wd} · 본운동 "&TEXT(I{tot},"0")&"분"'
            ws.Cells(2, 1).Font.Bold = False

        # 5) 계획 시트 글 · 시트 이름 칸
        pl = wb.Worksheets("사이클_계획")
        pl.Range("A1").Value2 = "14일 루틴 — 2026-12-14(월) 시작 · 일요일 집 날 · 하체 월(앞) / 금(뒤) 고정 · 세션 80분대"
        pl.Range("A2").Value2 = ("· 2026-12-10 ~ 12-13 대화로 짠 초안을 2026-12-14부터 정식으로(v23 · 사용자 2026-12-13). "
                                 "앱은 이 워크북의 사이클_<일차>_ 시트를 읽는다 — 시트 이름은 그 꼴을 지킬 것.")
        for r in range(1, 60):
            v = pl.Cells(r, 6).Value2
            if isinstance(v, str) and v in ren:
                pl.Cells(r, 6).Value2 = ren[v]
            c = pl.Cells(r, 3).Value2
            if isinstance(c, str) and DROP_TITLE in c:
                pl.Cells(r, 3).Value2 = c.replace(DROP_TITLE, "")
        a5 = str(pl.Range("A5").Value2 or "")
        if a5.startswith("· 세트") and "정식(v23)" not in a5:
            pl.Range("A5").Value2 = a5 + (" 정식(v23)에서 메인 넷 · 데드 백오프 · 힙 쓰러스트 · 핵 스쿼트 · 인클라인 바벨 · 오버헤드 슈러그는"
                                          f" v22처럼 증량표 수식(시작중량_설정 E열)으로 되돌렸다 — 14일 1사이클 = 증량표 {FIRST_RUNG}칸.")
        for n in days:
            ws = wb.Worksheets(ren[n])
            ws.Range("A1").Value2 = str(ws.Range("A1").Value2).replace(DROP_TITLE, "")
        g = wb.Worksheets("사이클_그립회전")
        g.Range("A1").Value2 = str(g.Range("A1").Value2).replace("14일 초안 —", "14일 루틴 —")

        # 6) 사이클 운용 칸 — 기준일 · 첫 칸 · 디로드(사용자 결정 전까지 0 = 없음)
        st = wb.Worksheets("시작중량_설정")
        lab = {st.Cells(r, 1).Value2: r for r in range(60, 100) if st.Cells(r, 1).Value2}
        r78, r79 = lab["사이클 1일차 기준일"], lab["1사이클 중량 칸"]
        r80, r81 = lab["첫 디로드 사이클"], lab["디로드 간격(사이클)"]
        serial = (START - datetime.date(1899, 12, 30)).days
        st.Cells(r78, 3).Value2 = serial
        st.Cells(r78, 4).Value2 = ("[2026-12-14 14일 루틴 · 사용자 2026-12-13] 14일 1사이클 1일차(1주 월). 앱이 이 날부터 14일씩 세어 오늘 일차를 낸다. "
                                   "쉬어서 밀리면 이 칸을 뒤로(계획 없이 쉰 날 = 기준일 뒤로 · 2026-12-04 확정). "
                                   "|| 옛 v22: 11/1 → 11/3(2026-12-04) · 10일 사이클 4사이클 12/3~12/12까지.")
        for r in (r79, r80, r81):
            st.Cells(r, 3).NumberFormat = "0"
        st.Cells(r79, 3).Value2 = FIRST_RUNG
        st.Cells(r79, 4).Value2 = (f"← 14일 1사이클이 쓰는 증량표 칸. v22 4사이클(12/3~12/12)이 17칸이라 {FIRST_RUNG}부터 이어진다 — "
                                   "중량은 14일 사이클마다 한 칸(같은 종목이 사이클에 한 번이면 한 세션에 한 칸). 앱이 이 칸 + 지난 사이클 수로 중량을 낸다")
        st.Cells(r80, 3).Value2 = 2      # 사용자 2026-12-13 "디로드도 하자" — 2사이클(12/28 ~ 1/10)
        st.Cells(r80, 4).Value2 = ("← 몇 번째 14일 사이클이 디로드인가. 2 = 2사이클(2026-12-28 ~ 2027-01-10) — 사용자 2026-12-13 \"디로드도 하자\" "
                                   "(v22 규칙 '증량 6칸 + 디로드 1'대로면 v22 6사이클 = 14일 2사이클). 디로드 사이클은 세트 절반 · 중량은 지난 사이클 칸 그대로(18) · 데드 건너뜀 · 앱이 계산")
        st.Cells(r81, 3).Value2 = 7      # 증량 6 + 디로드 1(사용자 2026-12-13)
        st.Cells(r81, 4).Value2 = ('← 첫 디로드 뒤로 몇 사이클마다 디로드인가. 7 = 증량 6사이클 + 디로드 1(사용자 2026-12-13 "6사이클 하고 나서 1사이클 디로드") → 디로드 2사이클(12/28~1/10) · 9사이클(2027-04-05~04-18) · 16사이클(07-12~07-25). 1RM 측정은 디로드 바로 뒤 사이클(10사이클 4/19~)')
        st.Cells(4, 3).Value2 = FIRST_RUNG

        try:
            wb.Windows(1).TabRatio = 0.976      # 시트 탭 넓게 · 가로 스크롤 막대 작게(사용자 2026-12-12)
        except Exception:
            pass
        xl.CalculateFull()
        wb.Save()
        tot = wb.Worksheets("사이클_계획").Range("D23").Value2
        print(f"완료 → {OUT.name} · 14일 세트 {tot} · 시트 {wb.Worksheets.Count}개")
        wb.Close(True)
    finally:
        xl.Quit()


if __name__ == "__main__":
    main()
