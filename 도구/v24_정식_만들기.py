"""v24 정식 워크북 만들기 — v23 사본 + v24 초안 시트 (2026-12-19 사용자: "시작일은 그냥 너가 바로 앱에 빌드해줘.
이번주 그냥 내가 알아서 운동하게..")

    python 도구/v24_정식_만들기.py            # 운동프로그램_상하6일_v24.xlsx 를 새로 만든다(있으면 멈춤)
    python 도구/v24_정식_만들기.py --force    # 있어도 다시 만든다 — 엑셀에서 직접 고친 게 있으면 사라진다

v23에서 그대로: 시작중량_설정(기준일 12/14 · 1사이클 18칸 · 디로드 2 · 2 · 7일) · 증량기록(메인 · 추적 보조 사다리 ·
스트렝스 '+' 두 칸 수식) · 배송(복귀_*) · 분할_* · 간접계수맵 등.
초안(자료/v24_상하6일_초안.xlsx · 도구/v24초안_만들기.py)에서: 일차 시트 D1~D7 · 주간_계획 · 3주_달력 · 2차_돌림표 ·
부위별_세트(→ 사이클_부위별) · 등_그립회전(6주 달력 · 보는 표) · v23에서_빠진것.

21일 사이클(v23과 같은 틀 · 기준일 12/14 그대로라 달력 · 디로드 날짜가 3주_달력과 같다):
  1~7일차 = v24 한 주(D1~D7) · 8~14일차 = 같은 주 한 번 더 · 15~21일차 = 스트렝스 주(메인 넷만 3회 · 무게 × 비율 ·
  세트 · 쉬는 시간 그대로 · 데드 백오프 없이 3 × 3 — 사용자 2026-12-19 "시간관리").
  12/14 ~ 16은 v23 1 ~ 3일차로 했고(기록은 그 일차로 남는다) 12/21(월) = 8일차부터 v24.

2026-12-20 사용자("21일차까지 이렇게 하지말고, 3주차에는 스트렝스이니깐, 그냥 스트렝스 a, b, c, d"): 일차 시트 21장 → 11장 —
  요일 시트 7장(사이클_월_… ~ 사이클_일_… · 1 · 2주가 같은 시트 · 3주 금 · 토 · 일도) + 스트렝스 A~D 4장(3주 월 ~ 목).
  앱은 안쪽에서 21일 틀(날짜 → 1주 월 · 2주 월 · 스트렝스 A …)을 그대로 쓰고, 화면엔 요일 · 스트렝스 이름만.
  사이클_계획 · 사이클_그립회전의 '날' 칸 = '1주 월' · '2주 화' · '스트렝스 A' · '3주 금' 꼴(앱이 읽는다).

v23 사이클_1~21 · 사이클_부위별 · 사이클_그립회전은 지우고, v23 사이클_계획은 값으로 굳혀 '사이클_계획_v23(옛)'으로 남긴다.
앱이 읽는 새 표: 사이클_계획(21일) · 사이클_그립회전(앱 회전표 꼴 — 등_그립회전 6주 달력을 일차로 펼침).
한 번 만든 뒤로는 v23 때처럼 이 워크북을 직접 고친다(엑셀 또는 COM) — 다시 돌리면 그 편집이 사라진다.
"""
import argparse
import re
import shutil
import sys
import tempfile
from pathlib import Path

import openpyxl
import win32com.client as w32

sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parent.parent
V23 = ROOT / "운동프로그램_14일사이클_v23.xlsx"
if not V23.exists():
    V23 = ROOT / "이전버전" / "운동프로그램_14일사이클_v23.xlsx"
DRAFT = ROOT / "자료" / "v24_상하6일_초안.xlsx"
OUT = ROOT / "운동프로그램_상하6일_v24.xlsx"
CLEN = 21
WD = "월화수목금토일"
WHEN = "2026-12-19"

# 일차 시트 D열 — 이 이름 줄만 증량표에 잇는다(v23과 같은 칸). 나머지는 숫자(앱 기록 무게)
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
# 스트렝스 주(15~18일차) — 그 칸 본운동 무게 × 비율(앱도 같은 식 · 1kg 반올림 · 20kg 아래로 안 내려감) · v23 3주차와 같은 비율
STRENGTH = {   # 요일(1~4): (메인, 증량표 행, 비율, 세트(None = 그대로), 시트 이름 꼬리, 메모)
    1: ("벤치프레스", 9, 1.1, None, "스트렝스A_벤치", "세이프티 핀 필수 · 바 경로 · 견갑 고정은 본운동과 같다."),
    2: ("스쿼트", 7, 1.02, None, "스트렝스B_스쿼트",
        "무릎: 아침 · 운동 중 통증 0~1일 때만 이 무게 · 2 이상이면 앱 판정 칸 [무릎 2+] — 그날 × 0.8 · 같은 세트 × 3 · 판정 없음 · "
        "깊이는 통증 없는 데까지(세이프티를 그 깊이에)."),
    3: ("시티드 바벨 밀리터리 프레스", 10, 1.1, None, "스트렝스C_밀리터리",
        "오른 앞 어깨 찝힘(2026-10) 오면 그 세트에서 끝 · 팔꿈치는 바 바로 아래."),
    4: ("데드리프트", 8, 1.02, 3, "스트렝스D_데드",
        "백오프 없음(톱 1 + 백오프 2 → 3세트 × 3) · 스트랩은 마지막 세트만(악력도 훈련) · 엉덩이 뒤 당김(2026-10 햄스트링 근위부 이력) 오면 그 세트에서 끝."),
}
STR_WK = 30
STR_MEMO = ("[스트렝스 주 · 3주마다 · 사용자 2026-12-19] 평소 세트 · 쉬는 시간 그대로 3회(시간 같음 — 사용자 '시간관리') · 무게 = 그 칸 × {r} — "
            "추정 1RM의 87% 언저리(한계 4회 무게). 앞 세트는 3회를 깨끗하게 · 마지막 세트만 최대 반복(깨끗한 반복만 · 6회에서 멈춤). "
            "스트렝스 판정(v23과 같음 — 앱 이 줄 [달성 · 미달 · 초과]): 3회 세트를 못 채우면 미달 → 다음 사이클 그 종목 칸 유지 · "
            "마지막 세트 6회 이상이면 초과 → 본운동도 달성이면 +2칸(미달이었으면 +1칸) · 그 밖엔 달성 → 본운동 결과대로. "
            "엑셀 증량기록 미달 칸에 옮길 땐 합친 값(+ = 2칸 · O = 1칸 · X = 유지). {m}")
MAIN = {1: "벤치프레스", 2: "스쿼트", 3: "시티드 바벨 밀리터리 프레스", 4: "데드리프트"}
G2 = {1: "2차 — 월 새벽 · 어깨", 2: "2차 — 아침 · 팔", 3: "2차 — 아침 · 어깨", 4: "2차 — 아침 · 팔",
      5: "2차 — 아침 · 어깨", 6: "2차 — 아침 · 팔", 7: "2차 없음"}
G1 = {1: "1차 — 16:20 · 상체 A (벤치)", 2: "1차 — 16:20 · 하체 A (스쿼트)", 3: "1차 — 16:20 · 상체 B (시티드 밀리터리)",
      4: "1차 — 16:20 · 하체 B (데드)", 5: "1차 — 16:20 · 상체 C (인클라인 바벨)", 6: "1차 — 16:20 · 하체 C (핵)",
      7: "일요일 — 오후 3~4시 (1차 대신)"}
G1S = {1: "1차 — 16:20 · 스트렝스 A · 벤치 3회", 2: "1차 — 16:20 · 스트렝스 B · 스쿼트 3회",
       3: "1차 — 16:20 · 스트렝스 C · 시티드 밀리터리 3회", 4: "1차 — 16:20 · 스트렝스 D · 데드 3회"}
SESSION = {1: "상체 A — 벤치 (+ 새벽 2차 어깨)", 2: "하체 A — 스쿼트 (+ 아침 2차 팔)", 3: "상체 B — 시티드 밀리터리 (+ 아침 2차 어깨)",
           4: "하체 B — 데드 (+ 아침 2차 팔)", 5: "상체 C — 인클라인 바벨 (+ 아침 2차 어깨)", 6: "하체 C — 핵 (+ 아침 2차 팔)",
           7: "덤벨 숄더 프레스 + 자잘한 것 (1차 · 2차 없음)"}
SESSION_S = {1: "벤치 3회 (+ 상체 A 나머지 · 2차 어깨)", 2: "스쿼트 3회 (+ 하체 A 나머지 · 2차 팔)",
             3: "시티드 밀리터리 3회 (+ 상체 B 나머지 · 2차 어깨)", 4: "데드 3 × 3 (+ 하체 B 나머지 · 2차 팔)"}
SL = "ABCD"


def day_lab(i):
    """21일 틀 안쪽 번호 → 시트 · 앱에 적는 날 이름(2026-12-20 사용자 — 일차 번호 대신). build_mobile day_of_label과 짝"""
    w, b = (i - 1) // 7 + 1, (i - 1) % 7 + 1
    return f"스트렝스 {SL[b - 1]}" if w == 3 and b in STRENGTH else f"{w}주 {WD[b - 1]}"


def key_of(i):
    """안쪽 번호 → 일차 시트 키(요일 1~7 · 스트렝스 'A'~'D')"""
    b = (i - 1) % 7 + 1
    return SL[b - 1] if i > 14 and b in STRENGTH else b


def find_row(ws, col, pred, start=1, stop=90):
    for r in range(start, stop):
        if pred(ws.Cells(r, col).Value2):
            return r
    return None


def grip_rows(v23_path, draft_path):
    """등_그립회전(6주 달력 · 요일 × 주) → 앱 회전표 줄 [안쪽 번호, 종목, [그립…]] — 1주 = 1~7 · 2주 = 8~14 · 3주 = 15~21 ·
    4~6주 = 다음 사이클. 그래서 일차마다 [그 주, 그 주 + 3] 두 칸(같으면 한 칸 = 고정). 자세 큐(' | ' 뒤)는 v23 회전표에서."""
    norm = lambda t: re.sub(r"\s+", "", re.sub(r"양손|원암|[()·]", " ", t or ""))
    v = openpyxl.load_workbook(v23_path, data_only=True)["사이클_그립회전"]
    cue = {}
    for r in range(6, 17):
        n = v.cell(r, 2).value
        for c in range(4, 7):
            t = str(v.cell(r, c).value or "")
            if n and "|" in t:
                g, q = t.split("|", 1)
                cue.setdefault(n, {})[norm(g)] = q.strip()
    d = openpyxl.load_workbook(draft_path, data_only=True)["등_그립회전"]
    hdr = next(r for r in range(1, 20) if d.cell(r, 1).value == "요일")
    out = []
    for r in range(hdr + 1, hdr + 20):
        wd, name = d.cell(r, 1).value, d.cell(r, 2).value
        if not wd or wd not in WD:
            break
        name = str(name).split(" (FST-7")[0].strip()
        if name.startswith("케이블 로우 ("):      # 이름에 그립이 들어 있는 고정 줄 — 꼬리표 없이
            continue
        g6 = [re.sub(r"\s*·\s*[상중하]$", "", str(d.cell(r, 4 + k).value or "")).strip() for k in range(6)]
        base = WD.index(wd) + 1
        for j in range(3):
            gs = [g6[j], g6[j + 3]]
            if gs[0] == gs[1]:
                gs = gs[:1]
            full = [g + (f" | {cue[name][norm(g)]}" if norm(g) in cue.get(name, {}) else "") for g in gs]
            out.append([base + 7 * j, name, full])
    return sorted(out, key=lambda x: x[0])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--force", action="store_true")
    a = ap.parse_args()
    if OUT.exists() and not a.force:
        sys.exit(f"[중단] {OUT.name}가 이미 있다 — 엑셀에서 고친 게 있으면 사라지니 --force는 대조한 뒤에만")
    GR = grip_rows(V23, DRAFT)
    # OneDrive 폴더에서 같은 이름 파일을 다시 만들면 엑셀이 캐시의 옛 판을 연다(2026-12-13) — 임시 폴더에서 조립하고 끝에 복사
    tmp = Path(tempfile.mkdtemp(prefix="v24_"))
    work, draft = tmp / OUT.name, tmp / DRAFT.name
    shutil.copyfile(V23, work)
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

        # 1) v23 계획은 값으로 굳혀 남긴다(사이클 시트를 지우면 수식이 #REF!가 된다)
        ws = wb.Worksheets("사이클_계획")
        ur = ws.UsedRange
        ur.Value = ur.Value
        ws.Name = "사이클_계획_v23(옛)"
        # 2) v23 사이클 시트 · 부위별 · 그립표 지우기
        for ws in [s for s in wb.Worksheets if s.Name.startswith("사이클_") and "(옛)" not in s.Name]:
            ws.Delete()

        # 3) 초안 시트를 한 번에 복사(서로 걸린 수식이 이 워크북 안으로 따라온다)
        names = [s.Name for s in src.Worksheets]
        days = [n for n in names if n[:1] == "D" and n[1:2].isdigit()]
        if len(days) != 7:
            sys.exit(f"[중단] 초안 일차 시트가 7개가 아니다: {days}")
        src.Worksheets(tuple(names)).Copy(Before=wb.Worksheets("분할_주간계획"))
        src.Close(False)
        for link in (wb.LinkSources(1) or ()):
            wb.ChangeLink(link, wb.FullName, 1)
        sheet = {}
        for n in days:
            i = int(n[1])
            if n[3:4] != WD[i - 1]:
                sys.exit(f"[중단] 초안 시트 {n} — 'D{i}_{WD[i - 1]}_…' 꼴이 아니다")
            sheet[i] = f"사이클_{n[3:]}"                 # 사이클_월_상체A_벤치 — 요일 시트(1 · 2주 · 3주 금 ~ 일이 같이 쓴다)
            wb.Worksheets(n).Name = sheet[i]
        wb.Worksheets("부위별_세트").Name = "사이클_부위별"

        # 4) 스트렝스 A~D = 월 ~ 목 요일 시트 사본(일 시트 뒤에 차례로)
        for b in STRENGTH:
            nxt = wb.Worksheets("분할_주간계획")             # After=는 새 통합문서로 빠진다(2026-12-19) — Before=로
            wb.Worksheets(sheet[b]).Copy(Before=nxt)
            last = wb.Sheets(nxt.Index - 1)
            if not str(last.Name).startswith(sheet[b][:20]):
                sys.exit(f"[중단] {sheet[b]} 복사본을 못 찾았다(활성 시트 {last.Name})")
            sheet[SL[b - 1]] = f"사이클_{STRENGTH[b][4]}"
            last.Name = sheet[SL[b - 1]]

        # 5) 일차 시트 다듬기 — 요일 7장 + 스트렝스 4장
        tot_row = {}
        for i in list(range(1, 8)) + list(SL):
            strength = isinstance(i, str)
            b = SL.index(i) + 1 if strength else i
            try:
                ws = wb.Worksheets(sheet[i])
            except Exception:
                sys.exit(f"[중단] {sheet[i]} 없음 — 있는 시트: {[x.Name for x in wb.Worksheets]}")
            hdr = find_row(ws, 1, lambda v: v == "#")
            cols = {ws.Cells(hdr, c).Value2: c for c in range(1, 25) if ws.Cells(hdr, c).Value2}
            cJ, cP = cols["v24 초안 메모"], cols["v23 메모(그대로)"]
            tot = find_row(ws, 4, lambda v: v == "하루 합계", hdr)
            # 메모 = 초안 메모 || v23 메모 · 추적 칸 수식
            for r in range(hdr + 1, tot):
                nm = ws.Cells(r, 2).Value2
                if not nm:
                    continue
                j = str(ws.Cells(r, cJ).Value2 or "").strip()
                p = str(ws.Cells(r, cP).Value2 or "").strip()
                if p:
                    ws.Cells(r, cJ).Value2 = " || ".join(x for x in (j, p) if x)
                if nm in TRACK:
                    ws.Cells(r, 4).Formula = TRACK[nm]
            ws.Cells(hdr, cJ).Value2 = "메모"
            ws.Columns(cP).Delete()

            # 스트렝스 주 — 메인 줄만 3회 · 램프 이름 따라 · 데드 백오프 줄 지움
            if strength:
                main, srow, rat, sets, _, memo = STRENGTH[b]
                r = find_row(ws, 2, lambda v: v == main, hdr, tot)
                ws.Cells(r, 2).Value2 = f"{main} (3회)"
                ws.Cells(r, 4).Formula = f"=MAX(20,MROUND(시작중량_설정!$E${srow}*{rat},1))"
                ws.Cells(r, 6).Value2 = "3"
                ws.Cells(r, 7).Value2 = STR_WK
                if sets:
                    ws.Cells(r, 5).Value2 = sets
                    ws.Cells(r, 12).Value2 = None          # 세트별 휴식은 세트 수가 바뀌면 안 맞는다
                ws.Cells(r, 10).Value2 = STR_MEMO.format(r=rat, m=memo) + " || " + str(ws.Cells(r, 10).Value2 or "")
                rr = find_row(ws, 2, lambda v: v == f"{main} 램프", hdr, tot)
                if rr:
                    ws.Cells(rr, 2).Value2 = f"{main} (3회) 램프"
                rb = find_row(ws, 2, lambda v: v == f"{main} 백오프", hdr, tot)
                if rb:
                    ws.Rows(rb).Delete()
                    tot -= 1
            ws.Cells(tot, 4).Value2 = "세트 합계"
            tot_row[i] = tot

            # 묶음 머리글 — 앱 화면엔 짧게, 원래 글은 아래 해설로
            heads = [r for r in range(hdr + 1, tot) if ws.Cells(r, 1).Value2 and not ws.Cells(r, 2).Value2]
            if len(heads) != 2:
                sys.exit(f"[중단] {sheet[i]} 묶음 머리글이 2개(2차 · 1차)가 아니다: {heads}")
            o2, o1 = (str(ws.Cells(r, 1).Value2) for r in heads)
            ws.Cells(heads[0], 1).Value2 = G2[b]
            ws.Cells(heads[1], 1).Value2 = G1S[b] if strength else G1[b]

            # 위쪽 — 제목 · 설명은 아래로 · 메인 줄(앱 메인 카드 · 램프)
            desc = str(ws.Range("A3").Value2 or "").strip()
            ws.Range("A3").Value2 = None
            if strength:
                # 앱은 첫 ' — ' 앞(요일)을 떼고 제목으로 쓴다 → 앱 제목 '스트렝스 A — 벤치프레스 3회 + …'
                ws.Range("A1").Value2 = (f"3주 {WD[b - 1]} — 스트렝스 {i} — "
                                         f"{MAIN[b].replace('시티드 바벨 밀리터리 프레스', '시티드 밀리터리')} 3회 + 나머지는 {WD[b - 1]}요일 그대로")
            if b in MAIN and not strength:
                ws.Range("A4").Value2 = "메인: " + MAIN[b]
                ws.Range("A4").Font.Bold = True

            # 아래 해설 — 앱 '구성 근거'('[ ]' 소제목 + '·' 줄)
            foot = find_row(ws, 1, lambda v: bool(v), tot + 1, tot + 30)
            old = []
            if foot:
                r = foot
                while ws.Cells(r, 1).Value2:
                    old.append(str(ws.Cells(r, 1).Value2))
                    ws.Cells(r, 1).Value2 = None
                    r += 1
            else:
                foot = tot + 2
            lines = [(f"[이 날 구성 — 스트렝스 {i} (3주 {WD[b - 1]} · 3주마다 · 사용자 2026-12-19)]" if strength
                      else "[이 날 구성 — v24 상하 주 6일 (2026-12-21~)]")]
            if strength:
                lines.append(f"· 스트렝스 {i} = {WD[b - 1]}요일 시트와 같고 메인만 3회 · 무게 × 비율 · 세트 · 쉬는 시간 그대로(시간이 같다) · "
                             "데드는 백오프 없이 3 × 3 — 3주_달력 시트. 이 시트는 그 요일 시트의 사본이라 요일 시트를 고치면 여기도 같이 고친다.")
            elif b >= 5:
                lines.append(f"· 이 시트를 1주 · 2주 · 3주 {WD[b - 1]}요일이 같이 쓴다(3주는 스트렝스 주지만 금 · 토 · 일은 그대로).")
            else:
                lines.append(f"· 이 시트를 1주 · 2주 {WD[b - 1]}요일이 같이 쓴다 · 3주 {WD[b - 1]}요일은 스트렝스 {SL[b - 1]} 시트.")
            lines += ["· " + desc, "· 2차: " + o2, "· 1차: " + o1] + ["· " + t for t in old]
            for k, t in enumerate(lines):
                c = ws.Cells(foot + k, 1)
                c.Value2 = t
                c.Font.Bold = (k == 0)
                c.WrapText = False

        # 6) 사이클_계획(21일 · 앱이 읽는다)
        pl = wb.Worksheets.Add(Before=wb.Worksheets("주간_계획"))
        pl.Name = "사이클_계획"
        notes = [
            "v24 상하 주 6일 — 3주 사이클(1 · 2주 = v24 요일 시트 · 3주 = 스트렝스 A~D + 금 · 토 · 일) · 기준일 2026-12-14 · v24는 12/21(2주 월)부터",
            "· 2026-12-16 ~ 19 대화로 짠 v24 초안(오후 1차 상하 주 6일 + 아침 2차 어깨 · 팔 격일)을 정식으로(사용자 2026-12-19 "
            "\"시작일은 그냥 너가 바로 앱에 빌드해줘. 이번주 그냥 내가 알아서 운동하게\").",
            "· 1주 · 2주 = 요일 시트(월~일) 그대로 두 번 · 3주 = 스트렝스 A(월) · B(화) · C(수) · D(목) + 금 · 토 · 일 요일 시트"
            "(메인 넷만 3회 · 무게 × 비율 · 세트 · 쉬는 시간 그대로 — 사용자 '시간관리'). 데드는 백오프 없이 3 × 3. "
            "일차 번호 대신 이름(사용자 2026-12-20).",
            "· 기준일 · 증량표 칸 · 디로드는 v23 그대로 — 12/14가 1사이클 1주 월이라 12/21 = 2주 월 · 스트렝스 주 12/28 · 1/18 · "
            "디로드 1/25 · 3/15 · 5/3(6주 운동 + 1주). 12/14 ~ 16은 v23 1 ~ 3일차로 했다(기록은 그 일차로 남는다).",
            "· 메인 무게는 3주 사이클마다 한 칸(v23과 같음) — 1 · 2주는 같은 무게 · 스트렝스 주는 그 칸 × 비율.",
            "· 일차 시트 = 아침 2차 묶음 + 오후 1차 묶음(16:20) · 주황 웜업 줄(메인 램프 · 예열 1세트)은 앱이 그대로 읽는다 · 세트 합계에서 빠짐.",
        ]
        for k, t in enumerate(notes):
            pl.Cells(1 + k, 1).Value2 = t
        pl.Cells(1, 1).Font.Bold = True
        H = 8
        for c, t in enumerate(("날", "요일", "세션", "세트", "본운동(분)", "시트"), 1):
            pl.Cells(H, c).Value2 = t
            pl.Cells(H, c).Font.Bold = True
        for i in range(1, CLEN + 1):
            b, r, k = (i - 1) % 7 + 1, H + i, key_of(i)
            strength = isinstance(k, str)
            pl.Cells(r, 1).Value2 = day_lab(i)
            pl.Cells(r, 2).Value2 = WD[b - 1]
            pl.Cells(r, 3).Value2 = SESSION_S[b] if strength else SESSION[b]
            pl.Cells(r, 4).Formula = f"='{sheet[k]}'!E{tot_row[k]}"
            pl.Cells(r, 5).Formula = f"='{sheet[k]}'!I{tot_row[k]}"
            pl.Cells(r, 6).Value2 = sheet[k]
        r = H + CLEN + 1
        pl.Cells(r, 3).Value2 = "21일 세트"
        pl.Cells(r, 4).Formula = f"=SUM(D{H + 1}:D{H + CLEN})"
        pl.Cells(r + 1, 3).Value2 = "주당 세트"
        pl.Cells(r + 1, 4).Formula = f"=ROUND(D{r}*7/21,1)"
        pl.Cells(r + 2, 1).Value2 = ("세트 = 실제 세트(FST-7 = 7 · 앱 세트 합계) · 셈 세트(FST-7 = 4)는 주간_계획 · 사이클_부위별. "
                                     "본운동(분) = 2차 + 1차(웜업 줄 포함) · 운동 전 웜업 · 샤워 제외.")
        pl.Columns("A:B").ColumnWidth = 9
        pl.Columns("C").ColumnWidth = 46
        pl.Columns("F").ColumnWidth = 28

        # 7) 사이클_그립회전(앱 회전표 꼴) — 등_그립회전 6주 달력을 일차로
        g = wb.Worksheets.Add(After=wb.Worksheets("등_그립회전"))
        g.Name = "사이클_그립회전"
        g.Cells(1, 1).Value2 = "v24 — 등 그립 회전표(앱이 읽는 꼴) · 보는 표는 등_그립회전(6주 달력)"
        g.Cells(1, 1).Font.Bold = True
        g.Cells(2, 1).Value2 = ("등_그립회전의 1 · 2 · 3주 = 한 사이클 · 4~6주 = 다음 사이클 같은 날. 그래서 날마다 "
                                "회전 1(홀수 사이클) · 회전 2(짝수 사이클) 두 칸 — 두 칸이 같으면 주기 1(고정). ' | ' 뒤는 자세 큐(앱 화면만). "
                                "날 = '1주 월' · '2주 수' · '스트렝스 A'(3주 월) · '3주 금' 꼴(앱이 읽는다).")
        g.Cells(3, 1).Value2 = "회전 시작 사이클"
        g.Cells(3, 3).Value2 = 1
        g.Cells(3, 4).Value2 = "← 1사이클(12/14~)이 회전 1. 디로드 주는 사이클 번호를 안 써서 회전이 이어진다(6주 달력과 같음)."
        for c, t in enumerate(("날", "종목 (일차 시트 이름 그대로)", "주기", "회전 1", "회전 2", "회전 3", "메모",
                               "원암 ↔ 양손 (2사이클)"), 1):
            g.Cells(5, c).Value2 = t
            g.Cells(5, c).Font.Bold = True
        for k, (d, name, gs) in enumerate(GR):
            r = 6 + k
            g.Cells(r, 1).Value2 = day_lab(d)
            g.Cells(r, 2).Value2 = name
            g.Cells(r, 3).Value2 = len(gs)
            for m, t in enumerate(gs):
                g.Cells(r, 4 + m).Value2 = t
            g.Cells(r, 7).Value2 = ("고정" if len(gs) == 1 else "주마다 번갈아 — 같은 날은 사이클마다")
        g.Cells(6 + len(GR) + 1, 1).Value2 = ("· 케이블 로우 (오버 · 와이드 바) · (언더 · 원암)은 이름에 그립이 들어 있어 이 표에 없다(늘 같은 그립). "
                                              "해머 로우 · 인클라인 덤벨 로우는 고정이지만 꼬리표(지난번 비교)를 v23과 같게 하려고 넣었다.")
        g.Columns("B").ColumnWidth = 26
        g.Columns("D:F").ColumnWidth = 30

        # 8) 사이클 운용 칸 — 기준일 · 첫 칸 · 디로드는 v23 그대로, 설명만
        st = wb.Worksheets("시작중량_설정")
        lab = {st.Cells(r, 1).Value2: r for r in range(60, 100) if st.Cells(r, 1).Value2}
        r78 = lab["사이클 1일차 기준일"]
        st.Cells(r78, 4).Value2 = ("[v24 · 사용자 2026-12-19] 기준일 그대로 — 12/14 = 1사이클 1주 월이라 v24 첫 주 12/21 = 2주 월. "
                                   "|| " + str(st.Cells(r78, 4).Value2 or ""))

        try:
            wb.Windows(1).TabRatio = 0.976      # 시트 탭 넓게 · 가로 스크롤 막대 작게(사용자 2026-12-12)
        except Exception:
            pass
        xl.CalculateFull()
        wb.Save()
        tot = pl.Cells(H + CLEN + 1, 4).Value2
        print(f"완료 → {OUT.name} · 21일 세트 {tot} · 주당 {pl.Cells(H + CLEN + 2, 4).Value2} · 시트 {wb.Worksheets.Count}개 · 그립 줄 {len(GR)}")
        for i in range(1, CLEN + 1):
            print(f"  {pl.Cells(H + i, 1).Value2:<8} {pl.Cells(H + i, 4).Value2:>4}세트 {pl.Cells(H + i, 5).Value2:>5}분  {sheet[key_of(i)]}")
        wb.Close(True)
    finally:
        xl.Quit()
    shutil.copyfile(work, OUT)
    shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
