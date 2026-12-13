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
    # 3주차 스트렝스 주(2026-12-13) — 그 칸 본운동 무게 × 비율(앱도 같은 식 · 1kg 반올림 · 20kg 아래로 안 내려감)
    "스쿼트 (3회)": "=MAX(20,MROUND(시작중량_설정!$E$7*1.02,1))",
    "정지 스쿼트 (2초)": "=MAX(20,MROUND(시작중량_설정!$E$7*0.8,1))",
    "벤치프레스 (3회)": "=MAX(20,MROUND(시작중량_설정!$E$9*1.1,1))",
    "정지 벤치프레스": "=MAX(20,MROUND(시작중량_설정!$E$9*0.95,1))",
    "클로즈그립 벤치프레스": "=MAX(20,MROUND(시작중량_설정!$E$9*0.89,1))",
    "시티드 바벨 밀리터리 프레스 (3회)": "=MAX(20,MROUND(시작중량_설정!$E$10*1.1,1))",
    "시티드 바벨 밀리터리 프레스 (5회)": "=MAX(20,MROUND(시작중량_설정!$E$10*0.95,1))",
    "데드리프트 (3회)": "=MAX(20,MROUND(시작중량_설정!$E$8*1.02,1))",
}
CLEN = 21                               # 2026-12-13 3주 사이클 — 1 · 2주 = 14일 루틴 · 3주 = 스트렝스 주

DROP_TITLE = " — 지금 3일차 등 그대로"     # 초안 때 설명(v22 3일차) — 정식 제목에선 뗀다
BB_OLD = "날개뼈 쓰는 날(2 · 3 · 5 · 8일차)의 활성화 · 한계까지 안 감. 하체 날(1 · 4 · 7)은 뺀다."
BB_NEW = "날개뼈 쓰는 날(2 · 3 · 4 · 9 · 13 · 16 · 18 · 20일차)의 활성화 · 한계까지 안 감. 하체 날(1 · 5 · 8 · 12 · 15 · 17 · 19)은 뺀다."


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
        8: (None, [d8 + " → 핵 스쿼트 빈 썰매 × 10(발 반 발 위 · 왼 앞꿈치 쏠림 확인) → 핵 램프 50% × 8 · 75% × 4(앱이 계산) — 램프 중 왼 무릎 3/10 넘으면 그날 핵 스쿼트는 뺀다(2026-12-14 등척 홀드 → 2주 금).",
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
        # 3주차 스트렝스 주 — 램프는 앱 예열 칸(그 줄 무게의 %로 kg)
        15: (None, ["· 숏풋 · 가자미근 · 고관절 동적 2종 · 레그 익스텐션 ↔ 라잉 레그 컬 가볍게 2라운드(1주 월과 같음 · 무게는 1일차 것의 50%).",
                    "· 1 · 2번 아우터 ↔ 이너 2라운드가 맨 앞(1주 월과 같음) — 앱 예열 1세트는 1번 아우터(그날 첫 고관절).",
                    "· 스쿼트(3회) 램프 4세트 — 빈 봉 × 5 → 50% × 5 → 70% × 3 → 85% × 1 · 세트 사이 60~120초(앱 예열 칸이 kg 계산).",
                    "· 프레스(5회) 램프 2세트 — 빈 봉 × 5 → 70% × 3."]),
        16: (None, ["· 케이블 외회전 가볍게 2세트 · 블랙번 · 머신 체스트 프레스 16kg × 12~15 2세트(1주 화와 같음).",
                    "· 벤치(3회) 램프 4세트 — 빈 봉 × 8 → 50% × 5 → 70% × 3 → 85% × 1 · 세트 사이 60~120초."]),
        17: (None, ["· 숏풋 · 가자미근 · 고관절 동적 2종 · 라잉 레그 컬 가볍게 2세트(1주 금과 같음).",
                    "· 데드(3회) 램프 3세트 — 60kg × 5 → 70% × 3 → 85% × 1 · 세트 사이 60~120초."]),
        18: (None, ["· 케이블 외회전 가볍게 2세트 · 블랙번(1주 목과 같음).",
                    "· 프레스(3회) 램프 3세트 — 빈 봉 × 5 → 60% × 3 → 80% × 1 · 클로즈그립은 70% × 5 한 세트."]),
        19: (None, ["· 숏풋 · 가자미근 · 고관절 동적 2종 · 레그 익스텐션 ↔ 라잉 레그 컬 가볍게 2라운드(1주 월과 같음).",
                    "· 1 · 2번 아우터 ↔ 이너 2라운드가 맨 앞 — 앱 예열 1세트는 1번 아우터.",
                    "· 정지 스쿼트 램프 3세트 — 빈 봉 × 5 → 60% × 3 → 80% × 2(멈춤 연습)."]),
        20: (None, ["· 케이블 외회전 가볍게 2세트 · 블랙번 · 머신 체스트 프레스 16kg × 12~15 2세트.",
                    "· 정지 벤치 램프 3세트 — 빈 봉 × 8 → 60% × 5 → 80% × 2(멈춤 연습)."]),
        21: (None, []),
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
    # 2026-12-13 OneDrive 폴더의 같은 이름 파일을 다시 만들면 엑셀이 새로 복사한 파일 대신 캐시의 옛 판을 연다
    # (v22 사본인데 '사이클_4_둔근'이 없다고 멈췄다) — 임시 폴더에서 조립하고 끝에 복사한다
    import tempfile
    tmp = Path(tempfile.mkdtemp(prefix="v23_"))
    work, draft = tmp / OUT.name, tmp / DRAFT.name
    shutil.copyfile(V22, work)
    shutil.copyfile(DRAFT, draft)

    xl = w32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.AskToUpdateLinks = False
    try:
        wb = xl.Workbooks.Open(str(work))
        try:
            wb.AutoSaveOn = False
        except Exception:
            pass
        src = xl.Workbooks.Open(str(draft), ReadOnly=True)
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
        if len(days) != CLEN:
            sys.exit(f"[중단] 초안 일차 시트가 {CLEN}개가 아니다: {days}")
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
            ws.Cells(foot, 1).Value2 = ("[이 날 구성 — 3주 사이클 스트렝스 주 (2026-12-13 사용자)]" if i > 14
                                        else "[이 날 구성 — 14일 루틴 (2026-12-14~)]")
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
        pl.Range("A1").Value2 = "3주 사이클 — 1 · 2주 = 14일 루틴(근비대) · 3주 = 스트렝스 주 · 2026-12-14(월) 시작 · 일요일 집 날"
        pl.Range("A2").Value2 = ("· 2026-12-10 ~ 12-13 대화로 짠 14일 초안을 2026-12-14부터 정식으로(v23 · 사용자 2026-12-13) · 같은 날 3주차 스트렝스 주를 붙여 21일 사이클로"
                                 "(사용자 \"3주 사이클 — 3주차에는 근력 · 스트렝스 훈련\"). 디로드 = 3주 사이클 2개(6주) 뒤 1주. "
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
        st.Cells(r78, 4).Value2 = ("[2026-12-14 3주 사이클 · 사용자 2026-12-13] 1사이클 1일차(1주 월). 앱이 이 날부터 21일씩(디로드 주는 7일) 세어 오늘 일차를 낸다. "
                                   "쉬어서 밀리면 이 칸을 뒤로(계획 없이 쉰 날 = 기준일 뒤로 · 2026-12-04 확정). "
                                   "|| 옛 v22: 11/1 → 11/3(2026-12-04) · 10일 사이클 4사이클 12/3~12/12까지.")
        for r in (r79, r80, r81):
            st.Cells(r, 3).NumberFormat = "0"
        st.Cells(r79, 3).Value2 = FIRST_RUNG
        st.Cells(r79, 4).Value2 = (f"← 1사이클이 쓰는 증량표 칸. v22 4사이클(12/3~12/12)이 17칸이라 {FIRST_RUNG}부터 이어진다 — "
                                   "중량은 3주 사이클마다 한 칸(본운동 메인은 사이클에 한 번이라 한 세션에 한 칸 · 스트렝스 주 무게는 그 칸 × 비율). 앱이 이 칸 + 지난 사이클 수로 중량을 낸다")
        # 2026-12-13 사용자 "6주 운동하고 1주 디로드" · 3주 사이클 → 사이클 2개 뒤 1주. 디로드 주는 사이클 번호를 따로 안 쓰고
        # 앞 사이클 뒤에 붙는다(1~7일차 · 세트 절반 · 데드 쉼 · 무게는 그 사이클 칸 그대로). 길이 칸은 새로 끼운다
        st.Cells(r80, 1).Value2 = "첫 디로드 주 — 몇 사이클 뒤"
        st.Cells(r80, 3).Value2 = 2
        st.Cells(r80, 4).Value2 = ("← 몇 번째 사이클이 끝난 뒤 첫 디로드 주가 오는가. 2 = 2사이클(1/4~1/24) 뒤 → 디로드 2027-01-25 ~ 01-31 "
                                   "(사용자 2026-12-13 \"6주 운동하고 1주 디로드\"). 디로드 주는 1~7일차를 세트 절반으로 · 데드 쉼 · 무게는 앞 사이클 칸 그대로 · 사이클 번호를 안 쓴다")
        st.Cells(r81, 3).Value2 = 2
        st.Cells(r81, 4).Value2 = ("← 그 뒤로 몇 사이클마다 디로드 주인가. 2 = 3주 사이클 2개(6주)마다 → 디로드 1/25 · 3/15 · 5/3 … "
                                   "1RM 측정은 디로드 바로 뒤 사이클(3/22~)")
        st.Rows(r81 + 1).Insert()
        r82 = r81 + 1
        st.Cells(r82, 1).Value2 = "디로드 주 길이(일)"
        st.Cells(r82, 3).NumberFormat = "0"
        st.Cells(r82, 3).Value2 = 7
        st.Cells(r82, 4).Value2 = "← 디로드 주 날 수(2026-12-13 사용자 — 1주). 0이면 옛 방식: 디로드 = 사이클 하나 통째(위 두 칸이 디로드 사이클 번호)"
        st.Cells(4, 3).Value2 = FIRST_RUNG

        # 2026-12-13 스트렝스 판정(사용자 "미달 혹은 달성 같은 거로 다음에 반영") — 증량기록 미달 칸에 '+' = 두 칸.
        # 앱 stepOf와 같은 규칙: 공란 · O = 한 칸 · 미달 반복수 · X = 유지 · + = 스트렝스 초과(본운동도 달성)라 한 칸 더.
        # 원래 수식 =IF(OR(D="",D="O"),A,C) 의 A(한 칸 오른 값)를 한 번 더 걸어 두 칸을 낸다
        import re as _re
        gr = wb.Worksheets("증량기록")
        pat = _re.compile(r'^=IF\(OR\((\$?[A-Z]+\$?\d+)="",\1="O"\),(IF\(MOD\(ROW\(\)-\d+,\$[A-Z]\$\d+\)=0,'
                          r'(\$?[A-Z]+\$?\d+)\+(\$[A-Z]\$\d+)\+\(MOD\(\3\+\4,5\)=4\),\3\)),\3\)$')
        n_plus = 0
        used = gr.UsedRange
        for r in range(1, used.Row + used.Rows.Count):
            for c in range(1, used.Column + used.Columns.Count):
                f = gr.Cells(r, c).Formula
                if not (isinstance(f, str) and f.startswith("=IF(OR(")):
                    continue
                m = pat.match(f)
                if m:
                    d, a, prev, inc = m.group(1), m.group(2), m.group(3), m.group(4)
                    gr.Cells(r, c).Formula = (f'=IF({d}="+",{a}+{inc}+(MOD({a}+{inc},5)=4),'
                                              f'IF(OR({d}="",{d}="O"),{a},{prev}))')
                    n_plus += 1
        print(f"  증량기록 '+' = 두 칸 수식 {n_plus}칸")

        try:
            wb.Windows(1).TabRatio = 0.976      # 시트 탭 넓게 · 가로 스크롤 막대 작게(사용자 2026-12-12)
        except Exception:
            pass
        xl.CalculateFull()
        wb.Save()
        tot = wb.Worksheets("사이클_계획").Range(f"D{9 + CLEN}").Value2
        print(f"완료 → {OUT.name} · {CLEN}일 세트 {tot} · 시트 {wb.Worksheets.Count}개")
        wb.Close(True)
    finally:
        xl.Quit()
    shutil.copyfile(work, OUT)
    shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
