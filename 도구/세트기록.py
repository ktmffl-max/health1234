"""세트 기록 — 폰 앱에서 복사한 텍스트를 세트기록.csv에 합치고, 일차 · 종목별 흐름을 보여 준다.

2026-11-13 사용자 요청: "2일차 관련 데이터 빼내 줘" 하면 그 일차의 모든 기록을 대화창에 흐름으로.
폰 기록은 폰 브라우저(localStorage wk-sets)에만 있다 — 앱 일차 화면의 'PC로 보낼 세트 기록 복사'를
Claude에게 붙여 넣으면 add로 여기 쌓는다. 같은 날짜 · 종목 · 세트는 새 값으로 덮는다.

  python 세트기록.py add 붙여넣은.txt      (또는 표준 입력)
  python 세트기록.py show --day 2          (2일차 전부 · 종목별 사이클 흐름)
  python 세트기록.py show --ex 벤치         (이름에 '벤치'가 든 종목 · 모든 일차)
  python 세트기록.py show --day 2 --ex 플라이
  python 세트기록.py time                  (날짜마다 실제 운동 시간 — 첫 세트 ~ 마지막 세트 시각, 2026-11-16부터)
  python 세트기록.py pull                  (구글 시트에서 받아 세트기록.csv를 시트와 같게 — 세션 시작 훅이 부른다)

2026-11-13 자동 저장: 앱이 기록할 때마다 구글 시트(구글시트_세트기록.gs)로 보내고, 세션을 열면 pull.
시트 주소는 .sync_url (git 제외 — 공개 저장소라서)에만 둔다.

2026-12-14 14일 루틴(v23): 일차 번호가 v22와 다르다 — 표는 일차가 아니라 '같은 이름 + 같은 꼬리표(그립 · FST-7)'로
묶고(앱 지난번과 같은 기준), 그 종목이 있는 14일 일차마다 보여 준다. v22 기록은 사이클 칸에 'v22·4'처럼 적힌다.
csv는 그대로(실제로 한 날 · 일차 · 이름 그대로).

2026-12-19 v24(사용자 "세트기록도 v24에 맞춰서 다시 편성해줘"): 보기 표 시트를 v24 요일(월~일)로 — 1 · 8 · 15일차가 월요일
(스트렝스 주 3회 줄도 그 요일 시트에). 같은 이름 · 같은 꼬리표 묶음은 그대로라 v23 · v22 기록도 이어진다 — 사이클 칸 'v23·1' · 'v22·4'.
지금 v24에 없는 종목은 'v24에 없는 종목' 시트. show --day는 일차 번호(1~21)나 요일 글자(월)로.
2026-12-20 사용자("3주차에는 스트렝스이니깐, 그냥 스트렝스 a, b, c, d"): 3주 월 ~ 목은 '스트렝스 A' ~ 'D' 시트로 따로(앱 탭과 같다 ·
이름은 앱 D.dayLab). 시트 = 월요일 ~ 일요일 · 스트렝스 A ~ D · show --day 스트렝스A(또는 A) · time도 그 이름으로.
2026-12-21 사용자("스트렝스주는 스트렝스 월 이렇게"): 스트렝스 A ~ D → 스트렝스 월 ~ 목 · show --day 스트렝스월(옛 A ~ D도 받음).
2026-12-21 오후 사용자 B안("B로 가고"): 스트렝스 탭이 요일 시트에 합쳐졌다 — 보기 표도 다시 월요일 ~ 일요일만
(스트렝스 주 '(3회)' 줄은 그 요일 시트 본래 이름 바로 뒤 · 12/19와 같은 꼴). show --day 스트렝스월 = 월요일.
2026-12-26 사용자("같은 요일끼리만 비교 · 저번에 기록된 것들은 기본 참고용으로만"): 요일 시트의 비교는 이번 루틴(START부터)의
같은 요일 + 같은 이름 + 같은 꼬리표만. 다른 요일 · 옛 루틴 기록은 맨 위 '참고' 한 줄(가장 최근 · 비교 안 함).
옛 루틴 기록 전부는 '옛 루틴 기록' 시트에 그대로(앱 sFind와 같은 기준).
"""
import argparse
import csv
import re
import sys
import urllib.request
from collections import OrderedDict
from pathlib import Path

CSV = Path(__file__).resolve().parent / "세트기록.csv"
COLS = ["날짜", "사이클", "일차", "종목", "세트", "무게", "횟수", "달성", "시각"]  # 시각 2026-11-16 — 세트 끝낸 HH:MM(앱이 오늘 기록할 때만)


def load():
    if not CSV.exists():
        return []
    with CSV.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    for r in rows:   # 시각 칸이 생기기 전 csv
        r.setdefault("시각", "")
        r["시각"] = r["시각"] or ""
    return rows


def save(rows):
    rows.sort(key=lambda r: (r["날짜"], r["일차"], r["종목"], int(r["세트"] or 0)))
    with CSV.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=COLS)
        w.writeheader()
        w.writerows(rows)


def parse_paste(text, strict=True):
    out = []
    for line in text.splitlines():
        line = line.rstrip("\r")
        if not line.strip() or line.startswith("#") or line.startswith("날짜\t"):
            continue
        p = line.split("\t")
        if len(p) < 8:
            if not strict:
                continue
            sys.exit(f"[중단] 칸이 8개가 아닌 줄: {line!r} — 앱 복사 텍스트를 그대로 붙여야 한다(탭 구분)")
        out.append(dict(zip(COLS, (p + [""] * len(COLS))[:len(COLS)])))
    return out


def cmd_add(a):
    text = Path(a.file).read_text(encoding="utf-8") if a.file else sys.stdin.read()
    new = parse_paste(text)
    rows = load()
    key = lambda r: (r["날짜"], r["종목"], r["세트"])
    idx = {key(r): i for i, r in enumerate(rows)}
    added = changed = 0
    for r in new:
        k = key(r)
        if k in idx:
            if rows[idx[k]] != r:
                rows[idx[k]] = r
                changed += 1
        else:
            idx[k] = len(rows)
            rows.append(r)
            added += 1
    save(rows)
    dates = sorted({r["날짜"] for r in new})
    print(f"세트기록.csv — 새 세트 {added} · 바뀐 세트 {changed} · 받은 날짜 {', '.join(dates) or '없음'} · 전체 {len(rows)}세트")


def cmd_pull(a):
    """시트가 원본이다 — 받은 내용으로 세트기록.csv를 통째로 맞춘다. 실패하면 csv는 그대로 두고 한 줄만 알린다."""
    uf = CSV.parent / ".sync_url"
    url = uf.read_text(encoding="utf-8").strip() if uf.exists() else ""
    if not url:
        print("세트기록 자동 저장: 아직 설정 안 됨 (.sync_url 없음)")
        return
    try:
        with urllib.request.urlopen(url, timeout=15) as r:
            text = r.read().decode("utf-8")
    except Exception as e:
        print(f"세트기록 자동 저장: 시트에서 못 받음 ({type(e).__name__}) — 세트기록.csv는 지난 것 그대로")
        return
    if not text.startswith("날짜	"):
        print("세트기록 자동 저장: 시트 응답이 표가 아님 (배포 권한 '모든 사용자' 확인) — csv 그대로")
        return
    new = parse_paste(text, strict=False)
    old = load()
    key = lambda r: (r["날짜"], r["종목"], r["세트"])
    ok, nk = {key(r): r for r in old}, {key(r): r for r in new}
    if not new and old:
        print(f"세트기록 자동 저장: 시트가 비어 있음 — csv {len(old)}세트는 지우지 않고 둔다")
        return
    add = len(nk.keys() - ok.keys())
    chg = sum(1 for k in nk if k in ok and ok[k] != nk[k])
    gone = len(ok.keys() - nk.keys())
    try:
        save(list(new))
    except PermissionError:
        print("세트기록 자동 저장: 세트기록.csv가 엑셀에 열려 있어 못 씀 — 엑셀을 닫고 '세트기록 받아 줘'라고 말하기")
        return
    last = max((r["날짜"] for r in new), default="-")
    msg = f"세트기록 자동 저장: 세트기록.csv {len(new)}세트 (새 {add} · 바뀜 {chg} · 지움 {gone}) · 마지막 기록 {last}"
    if write_view():
        msg += " · 세트기록_보기.xlsx 갱신"
    else:
        msg += " · 세트기록_보기.xlsx는 엑셀에 열려 있어 못 고침"
    print(msg)


VIEW = CSV.parent.parent / "세트기록_보기.xlsx"   # 2026-11-13 폴더 정리 — 스크립트 · csv · .sync_url은 도구/, 보는 파일만 운동/에


def write_view():
    """폴더에서 바로 열어 보는 비교 표(엑셀) — 세션 시작 때마다 새로 쓴다. 엑셀에 열려 있으면 건너뛴다"""
    try:
        import openpyxl
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        return False
    bl = list(blocks(load()))
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    # 2026-11-13 사용자 요청: 일차마다 시트 하나(1 · 2 · 3 · 4 · 5 · 7 · 8 — 휴식일 6 · 9 빼고) · 종목은 앱 카드 순서 · 그래프는 한 시트에 모아 둔다
    # 2026-12-19 v24 — 요일 시트 월~일(그 요일 일차들에 있는 종목의 이름 + 꼬리표 기록 전부 · 옛 판 기록 포함)
    for day in train_days(bl):
        sheet_day(wb.create_sheet(day if day == GONE else _lab_txt(day)), day, day_blocks(bl, day))
    charts(wb, card_order(bl))
    wb.views[0].tabRatio = 976   # 시트 탭 칸 넓게 · 가로 스크롤 막대 작게(사용자 2026-12-12 — 항상 고정)
    try:
        wb.save(VIEW)
        return True
    except PermissionError:
        return False


APP = CSV.parent.parent / "docs" / "index.html"   # 앱 배포본 — 카드 순서는 여기서 읽는다(build_mobile.py가 워크북에서 만든 것)


def _app_data():
    """앱 배포본의 계획 데이터(const D). 못 읽으면 빈 dict"""
    import json
    try:
        t = APP.read_text(encoding="utf-8")
        D, _ = json.JSONDecoder().raw_decode(t[t.index("const D = ") + len("const D = "):])
        return D
    except (OSError, ValueError):
        return {}


_MV = None


def disp_day(r):
    """표에 놓을 일차(옛 v22 histFrom 호환). 14일 루틴에선 표를 이름으로 묶어서 거의 그대로 r['일차']다"""
    global _MV
    if _MV is None:
        _MV = {}
        for k, src in (_app_data().get("histFrom") or {}).items():
            to, name = k.split("|", 1)
            for s0 in src:
                _MV[(str(s0), name)] = to
    return _MV.get((str(r["일차"]), r["종목"].split(" [")[0]), r["일차"])


START = "2026-12-17"   # v24 첫 기록일(2026-12-19 · 12/14 ~ 16은 v23 1 ~ 3일차) — 앱 D.progStart가 있으면 그 값
V23 = "2026-12-13"     # v23 첫 기록일 — 그 전은 v22 · 앱 D.v23Start가 있으면 그 값
GONE = "옛 루틴 기록"   # 2026-12-26 — v24 시작 전 기록 전부(전에는 v24에 없는 종목만)
WDS = "월화수목금토일"


def _start():
    return _app_data().get("progStart") or START


def _era(d):
    """옛 기록의 판 — v24 시작 전 · v23 시작 전"""
    return "v22" if d < (_app_data().get("v23Start") or V23) else "v23"


ORDER = list(WDS)   # 2026-12-21 B안 — 스트렝스 월 ~ 목도 그 요일 시트(오전엔 따로였다)


def _lab_long(day):
    """앱 일차(1~21) → 날 이름 '1주 월' · '스트렝스 월' · '3주 금'(앱 D.dayLab · 없으면 요일로 셈)"""
    lab = (_app_data().get("dayLab") or {}).get(str(day))
    if lab:
        return lab
    i = int(day)
    w, b = (i - 1) // 7 + 1, (i - 1) % 7
    return f"스트렝스 {WDS[b]}" if w == 3 and b < 4 else f"{w}주 {WDS[b]}"


def _wd(day):
    """앱 일차(1~21) → 시트 이름 키 — 요일 글자(1 · 2 · 3주 다 · 스트렝스 월도 '월' — 2026-12-21 B안)"""
    return re.sub(r"^(?:\d+주|스트렝스) ", "", _lab_long(day)) if str(day).isdigit() else str(day)


def _wd_days(wd):
    """시트 이름 키 → 그 날 앱 일차들(월 = 1 · 8 · 15(스트렝스 월))"""
    return [d for d in _app_ex() if _wd(d) == wd]


def _lab_txt(k):
    """시트 이름 키 → 글로 쓰는 이름(월 → 월요일 · 스트렝스 월 그대로)"""
    return f"{k}요일" if k in WDS else k


def _day_arg(v):
    """--day 값 → 시트 이름 키: 1~21 · 월 · 월요일 · 스트렝스월 · 옛 스트렝스A · A(= 월 — 2026-12-21 B안 스트렝스 날도 요일 시트)"""
    t = str(v).replace(" ", "").replace("_", "").replace("요일", "")
    if t.isdigit():
        return _wd(t)
    m = re.fullmatch(r"스트렝스([월화수목])", t)
    if m:
        return m.group(1)
    m = re.fullmatch(r"(?:스트렝스)?([A-Da-d])", t)
    return '월화수목'['ABCD'.index(m.group(1).upper())] if m else t


def _ord(k):
    return ORDER.index(k) if k in ORDER else 99


def _tagkey(t):
    """꼬리표 비교용 — '양손' · 괄호 · 가운뎃점을 뺀다(v22 '오버 넓게 · 양손' = 14일 '오버 넓게' · 앱 tagKey와 같은 식)"""
    t = re.sub(r"양손", " ", t or "")
    return re.sub(r"\s+", " ", re.sub(r"[()·]", " ", t)).strip()


def _app_ex():
    """앱 일차별 종목 dict 목록 {일차: [종목 …]} — 교대 종목은 짝 바로 뒤"""
    D = _app_data()
    out = {}
    for d, day in (D.get("back") or {}).items():
        ex = (day.get("ex") or []) + [x for _, g in (day.get("groups") or []) for x in g]
        L = []
        for e in ex:
            L.append(e)
            for k, v in (e.get("cv") or {}).items():
                if isinstance(v, dict) and v.get("name") and v["name"] != e.get("name"):
                    L.append(dict(v, s=e.get("s")))
            if e.get("sw"):   # 2026-12-28 바꾸기 버튼(랫풀다운 → 어시스트 풀업) — 바꾼 종목도 그 요일 시트에
                L.append(dict(e, **e["sw"]["b"]))
        out[d] = L
    return out


def _app_targets():
    """(일차, 종목) · 종목 → 목표 횟수. 앱에서 ✓만 누르고 횟수를 비우면 '목표 달성'으로 저장된다 — 보기 표에는
    그 목표 숫자를 넣는다(2026-11-17 사용자). '12~15'처럼 범위면 아래 끝(범위 달성이니 최소 그만큼).
    지금 앱 계획 기준이라 나중에 목표가 바뀌면 옛 기록도 새 목표로 읽힌다. v22 기록은 일차 번호가 달라 이름으로만"""
    out, by_name = {}, {}
    for d, L in _app_ex().items():
        for v in L:
            m = re.search(r"\d+", str(v.get("r") or ""))
            if v.get("name") and m:
                out.setdefault((d, v["name"]), m.group())
                by_name.setdefault(v["name"], m.group())
    return out, by_name


def _fill_reps(rows):
    """횟수 칸이 비고 달성(O)인 세트 — 앱 목표 횟수로 채운 사본. 원본 csv는 그대로(시트가 원본)"""
    tg, by_name = _app_targets()
    st = _start()
    out = []
    for r in rows:
        if not r["횟수"] and r["달성"] == "O":
            base = r["종목"].split(" [")[0]
            n = by_name.get(base) if r["날짜"] < st else (tg.get((str(r["일차"]), base)) or by_name.get(base))
            if n:
                r = dict(r, 횟수=n)
        out.append(r)
    return out


def _app_days():
    """요일별 종목 이름 목록(앱 카드 순서) — 그 요일 첫 일차(1주) 순서에 2 · 3주에만 있는 이름(스트렝스 '(3회)')을
    본래 이름 바로 뒤에 끼운다. 앱 파일이 없거나 못 읽으면 빈 dict — 그러면 이름순"""
    out = {}
    for d, L in _app_ex().items():
        names = out.setdefault(_wd(d), [])
        for e in L:
            n = e.get("name") or ""
            if n in names:
                continue
            base = n.replace(" (3회)", "")
            names.insert(names.index(base) + 1, n) if base != n and base in names else names.append(n)
    return out


def _dual():
    return set(_app_data().get("dual") or [])


def block_days(b):
    """이 묶음(이름 + 꼬리표)이 놓일 v24 요일들 — 그 이름이 있는 일차의 요일(2026-12-19 · 요일 순). 일반 ↔ FST-7 둘 다인
    이름은 FST-7 묶음은 7세트 줄이 있는 일차에만, 일반 묶음은 나머지에만"""
    dual, fst = _dual(), "FST-7" in b["grip"]
    out = []
    for d, L in _app_ex().items():
        for e in L:
            if e.get("name") == b["base"] and (b["base"] not in dual or fst == (e.get("s") == 7)):
                if _wd(d) not in out:
                    out.append(_wd(d))
                break
    return sorted(out, key=_ord)


def train_days(bl):
    """시트로 만들 요일 — 앱에서 종목이 있는 요일(월~일) + 지금 v24에 없는 종목이 있으면 GONE"""
    days = sorted({d for d, n in _app_days().items() if n}, key=_ord)
    if any(not b["days"] for b in bl):
        days.append(GONE)
    return days


def day_blocks(bl, day):
    """그 일차 시트에 놓을 묶음 — 앱 카드 순서. 같은 종목의 그립 · 방식 묶음은 나란히(최근 기록 먼저 놓인 순서)"""
    if day == GONE:
        return sorted([b for b in bl if not b["days"]], key=lambda b: b["base"])
    day = _day_arg(day)
    names = _app_days().get(day, [])
    hit = [b for b in bl if str(day) in b["days"]]
    return [b for _, b in sorted(enumerate(hit), key=lambda ib: (names.index(ib[1]["base"]) if ib[1]["base"] in names else len(names), ib[0]))]


def card_order(bl):
    """요일 순서대로 한 번씩(여러 요일에 있는 종목은 첫 요일 자리) — 터미널 show용"""
    seen, out = set(), []
    for d in train_days(bl):
        for b in day_blocks(bl, d):
            if id(b) not in seen:
                seen.add(id(b))
                out.append(b)
    return out


def sheet_day(ws, day, bl):
    """일차 시트 하나 — 종목 블록을 카드 순서대로 위에서 아래로"""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    if not bl:
        ws["A1"] = f"{_lab_txt(day)} — 아직 기록 없음(다음 {_lab_txt(day)} 운동부터 채워진다)"
        ws["A1"].font = Font(bold=True, size=11)
        ws.column_dimensions["A"].width = 60
        return
    N = max([b["n"] for b in bl] + [1])
    dd = " · ".join(f"3주 {WDS[(int(x) - 1) % 7]}" if _lab_long(x).startswith("스트렝스") else _lab_long(x)
                    for x in _wd_days(day))
    ws["A1"] = (f"{_lab_txt(day)}({dd}) 세트 기록" if day != GONE else "옛 루틴(v22 · v23) 기록 — 참고용") + \
        " — 앱 카드 순서 — 세션을 열 때마다 자동으로 새로 쓴다(직접 고치지 말 것) · " + ("같은 요일 · 같은 이름" if day != GONE else "같은 이름") + " · 같은 그립 · 같은 방식(FST-7)끼리 비교 · 사이클 'v23·1' · 'v22·4' = 옛 판 기록 · 진전 기준 = 추정 1RM"
    ws["A1"].font = Font(bold=True, size=11)
    head = ["날짜", "사이클"] + [f"{k}세트" for k in range(1, N + 1)] + \
           ["추정1RM", "±1RM", "최고무게", "±무게", "총횟수", "±횟수", "볼륨", "±볼륨"]
    ncol = len(head)
    T_FILL = PatternFill("solid", fgColor="DDE3EA")
    H_FILL = PatternFill("solid", fgColor="F2F4F7")
    OK_FILL = PatternFill("solid", fgColor="E3F2E6")
    UP, DN, MUTE = Font(color="1E7B34", bold=True), Font(color="C0392B", bold=True), Font(color="8A8F98")
    thin = Side(style="thin", color="D5D9E0")
    box = Border(bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    r = 3
    for b in bl:
        grip = f"   ‹{b['grip']}› — 같은 그립 · 방식끼리 비교" if b["grip"] else ""
        ws.cell(r, 1, f"{b['base']}{grip}").font = Font(bold=True, size=12)
        for c in range(1, ncol + 1):
            ws.cell(r, c).fill = T_FILL
        r += 1
        for c, h in enumerate(head, 1):
            x = ws.cell(r, c, h)
            x.font, x.fill, x.alignment, x.border = Font(bold=True, color="555B66"), H_FILL, center, box
        r += 1
        if b["ref"]:   # 참고 한 줄 — 흐리게 · 비교 없음
            q = b["ref"]
            for c, v in [(1, q["dt"]), (2, "참고")] + [(2 + k, _cell(x)) for k, x in q["sets"].items()] + \
                    [(3 + N, f"← {q['why']}" + ("" if b["sess"] else f" · {_lab_txt(day)} 첫 기록은 다음 운동부터"))]:
                x = ws.cell(r, c, v)
                x.font = MUTE
                if c < 3 + N:
                    x.alignment = center
            r += 1
        for s in b["sess"]:
            ws.cell(r, 1, s["dt"]).alignment = center
            ws.cell(r, 2, int(s["cyc"]) if str(s["cyc"]).isdigit() else s["cyc"]).alignment = center
            for k in range(1, N + 1):
                x = ws.cell(r, 2 + k)
                x.alignment = center
                if k in s["sets"]:
                    x.value = _cell(s["sets"][k])
                    if s["sets"][k]["달성"] == "O":
                        x.fill = OK_FILL
                elif k <= b["n"]:
                    x.value, x.font = "·", MUTE
            c0 = 3 + N
            vals = [(s["e1"], s["d_e1"], "0.0", "+0.0;-0.0"),
                    (s["top"], s["d_top"], "General", None),
                    (s["tot"], s["d_tot"], "0", "+0;-0"),
                    (s["vol"], s["d_vol"], "#,##0", "+#,##0;-#,##0")]
            for i, (v, dv, f1, f2) in enumerate(vals):
                a = ws.cell(r, c0 + 2 * i, round(v, 1) if v is not None else "-")
                a.number_format, a.alignment = f1, center
                d = ws.cell(r, c0 + 2 * i + 1)
                d.alignment = center
                if s["first"]:
                    if i == 0:
                        d.value, d.font = "첫 기록", MUTE
                elif dv is None:
                    if i == 1 and s["wtxt"]:
                        d.value = s["wtxt"]
                    else:
                        d.value, d.font = "—", MUTE
                elif abs(dv) < 1e-9:
                    d.value, d.font = "=", MUTE
                else:
                    dv = round(dv, 1)
                    d.value = int(dv) if dv == int(dv) else dv
                    d.number_format = f2 or ("+0;-0" if dv == int(dv) else "+0.0;-0.0")
                    d.font = UP if dv > 0 else DN
            r += 1
        if b["summary"]:
            ws.cell(r, 1, b["summary"]).font = Font(italic=True, color="1E5BA8")
            r += 1
        r += 1
    # 핀 무게('25 + 핀 + 1×12✓')처럼 긴 칸이 잘리지 않게 내용 폭에 맞춘다(한글 두 칸)
    sw = max([10] + [_w(_cell(x)) + 2 for b in bl for s in b["sess"] + ([b["ref"]] if b["ref"] else []) for x in s["sets"].values()])
    ww = max([8] + [_w(s["wtxt"]) + 2 for b in bl for s in b["sess"]])
    widths = [11, 7] + [sw] * N + [9, 8, 9, ww, 8, 7, 9, 8]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def charts(wb, bl):
    """'그래프' 시트 — 블록(일차 · 종목 · 그립 · 방식)마다 작은 선 그래프 하나, 2열 격자.
    지표 하나 · 축 하나: 추정 1RM(kg). 핀 무게라 1RM이 없는 종목은 총횟수. 두 번 이상 기록된 블록만.
    점 데이터는 숨긴 '_데이터' 시트에. y축은 0이 아니라 값 근처에서 시작해야 변화가 보인다"""
    from openpyxl.chart import LineChart, Reference
    from openpyxl.chart.label import DataLabel, DataLabelList
    from openpyxl.chart.layout import Layout, ManualLayout
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties
    from openpyxl.styles import Font
    gs = wb.create_sheet("그래프")
    ds = wb.create_sheet("_데이터")
    ds.sheet_state = "hidden"
    BLUE = "2A78D6"
    use = [b for b in bl if len(b["sess"]) >= 2]
    gs["A1"] = ("종목별 흐름 — 추정 1RM(핀 무게 종목은 총횟수) · 같은 요일 · 같은 이름 · 같은 그립 · 같은 방식끼리(옛 루틴은 따로 · 뒤쪽) · "
                f"두 번 이상 기록된 {len(use)}개" + (f" (한 번뿐인 {len(bl) - len(use)}개는 다음 기록부터)" if len(bl) > len(use) else ""))
    gs["A1"].font = Font(bold=True, size=11)
    if not use:
        gs["A3"] = "아직 같은 조건으로 두 번 이상 기록된 종목이 없다 — 다음 사이클부터 선이 생긴다"
        return
    dc = 1
    for i, b in enumerate(use):
        e1 = all(s["e1"] for s in b["sess"])
        key, label, unit = ("e1", "추정 1RM", "kg") if e1 else ("tot", "총횟수", "회")
        ds.cell(1, dc, "날짜")
        ds.cell(1, dc + 1, label)
        for j, s in enumerate(b["sess"], 2):
            ds.cell(j, dc, f"{s['dt']} {s['cyc']}사이클")
            v = s[key]
            ds.cell(j, dc + 1, round(v, 1) if v is not None else None)
        n = len(b["sess"])
        ch = LineChart()
        grip = f" ‹{b['grip']}›" if b["grip"] else ""
        ch.title = f"{b['dlabel']} · {b['base']}{grip} — {label}"
        ch.add_data(Reference(ds, min_col=dc + 1, min_row=1, max_row=n + 1), titles_from_data=True)
        ch.set_categories(Reference(ds, min_col=dc, min_row=2, max_row=n + 1))
        sr = ch.series[0]
        sr.graphicalProperties.line.solidFill = BLUE
        sr.graphicalProperties.line.width = 25400          # 2pt
        sr.marker.symbol = "circle"
        sr.marker.size = 8
        sr.marker.graphicalProperties.solidFill = BLUE
        sr.marker.graphicalProperties.line.solidFill = "FFFFFF"
        sr.smooth = False
        ch.legend = None                                    # 선 하나 — 제목이 이름이다
        vals = [s[key] for s in b["sess"] if s[key] is not None]
        lo, hi = min(vals), max(vals)
        pad = max((hi - lo) * 0.25, 1)
        ch.y_axis.scaling.min = max(0, int(lo - pad))
        ch.y_axis.scaling.max = int(hi + pad) + 1
        ch.y_axis.title = unit
        ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E3E5E8", w=6350))
        ch.y_axis.majorUnit = max(1, round((ch.y_axis.scaling.max - ch.y_axis.scaling.min) / 5))
        # 숫자는 마지막 점에만 — 지금 값이 어디인지
        off = dict(showSerName=False, showCatName=False, showLegendKey=False, showPercent=False, showBubbleSize=False)
        dl = DataLabel(idx=n - 1, showVal=True, dLblPos="t", **off)
        sr.dLbls = DataLabelList(dLbl=[dl], showVal=False, **off)
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ch.y_axis.number_format = "0"
        ch.width, ch.height = 15, 7.5
        ch.layout = Layout(manualLayout=ManualLayout(x=0.08, y=0.13, w=0.88, h=0.68))
        gs.add_chart(ch, f"{'A' if i % 2 == 0 else 'J'}{3 + (i // 2) * 16}")
        dc += 3


def fmt_set(r):
    w = r["무게"] or "?"
    reps = r["횟수"] or ("목표" if r["달성"] == "O" else "?")
    return f"{w}×{reps}" + ("" if r["달성"] == "O" else "(미체크)" if r["횟수"] else "")


import datetime
import unicodedata

DOW = "월화수목금토일"


def _w(t):
    """터미널 표시 폭 — 한글은 두 칸"""
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in t)


def _pad(t, n, right=False):
    sp = " " * max(0, n - _w(t))
    return sp + t if right else t + sp


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _cell(r):
    """한 세트 칸 — 52×9 · 달성(✓)이면 뒤에 ✓ · 횟수 없이 ✓만이면 52×목표"""
    w = r["무게"] or "?"
    if r["횟수"]:
        return f"{w}×{r['횟수']}" + ("✓" if r["달성"] == "O" else "")
    return f"{w}×목표✓" if r["달성"] == "O" else f"{w}×?"


def _arrow(now, before, unit=""):
    if now is None or before is None:
        return "—"
    d = now - before
    if abs(d) < 1e-9:
        return "="
    return f"{'▲' if d > 0 else '▼'}{abs(d):g}{unit}"


def _diff(a, b):
    return None if a is None or b is None else a - b


def _calc(ss):
    """세션 목록[(날짜, 사이클 글자, 꼬리표, 세트들)] → 계산값 목록. 바로 앞 세션과의 차이까지"""
    out, prev = [], None
    for d, cyc, tag, sets in ss:
        ws = [_num(x["무게"]) for x in sets.values()]
        top = max([x for x in ws if x is not None], default=None)
        reps = [int(x["횟수"]) for x in sets.values() if x["횟수"].isdigit()]
        tot = sum(reps) if reps else None
        vol = sum((_num(x["무게"]) or 0) * int(x["횟수"]) for x in sets.values()
                  if _num(x["무게"]) is not None and x["횟수"].isdigit()) or None
        # 핀 · 손목 단계처럼 숫자가 아닌 무게 — 첫 세트 글자 그대로 비교한다
        raw = next((x["무게"] for x in sets.values() if x["무게"]), "")
        # 추정 1RM(Epley) — 그날 가장 좋은 세트. 무게와 횟수를 숫자 하나로: 강해졌으면 오른다
        e1 = max(((_num(x["무게"]) or 0) * (1 + int(x["횟수"]) / 30) for x in sets.values()
                  if _num(x["무게"]) and x["횟수"].isdigit()), default=None)
        dt = f"{int(d[5:7])}/{int(d[8:])}"
        try:
            dt += f"({DOW[datetime.date.fromisoformat(d).weekday()]})"
        except ValueError:
            pass
        s = {"d": d, "dt": dt, "cyc": cyc or "-", "sets": sets, "top": top, "tot": tot, "vol": vol,
             "raw": raw, "e1": e1, "first": prev is None, "wtxt": "", "tag": tag,
             "d_e1": None, "d_top": None, "d_tot": None, "d_vol": None}
        if prev:
            s["d_e1"] = _diff(round(e1, 1) if e1 else None, round(prev["e1"], 1) if prev["e1"] else None)
            s["d_top"], s["d_tot"], s["d_vol"] = _diff(top, prev["top"]), _diff(tot, prev["tot"]), _diff(vol, prev["vol"])
            if s["d_top"] is None and raw != prev["raw"]:
                s["wtxt"] = f"{prev['raw'] or '?'} → {raw or '?'}"
        out.append(s)
        prev = s
    return out


def _summary(out):
    if len(out) < 2:
        return ""
    first, last = out[0], out[-1]
    if first["e1"] and last["e1"]:
        return (f"→ 첫 기록 대비 추정 1RM {first['e1']:.1f} → {last['e1']:.1f} "
                f"({(last['e1'] / first['e1'] - 1) * 100:+.1f}%) · {len(out)}회")
    if first["top"] is not None and last["top"] is not None:
        vv = f" · 볼륨 {(last['vol'] / first['vol'] - 1) * 100:+.0f}%" if first["vol"] and last["vol"] else ""
        return f"→ 첫 기록 대비 최고 무게 {_arrow(last['top'], first['top'], 'kg')}{vv} ({len(out)}회)"
    return ""


def blocks(rows):
    """종목 묶음마다 세션 목록과 계산값 — 터미널 표와 엑셀 표가 같이 쓴다.
    2026-12-26: 요일 묶음 = 이번 루틴의 (요일 · 이름 · 꼬리표) + ref(그 밖의 가장 최근 기록 하나 · 비교 안 함 · 없으면 None).
    같은 요일 기록이 아직 없어도 참고가 있으면 sess가 빈 묶음으로 나온다. 옛 루틴 기록은 (이름 · 꼬리표)로 묶어 GONE 시트에.
    옛 기록은 일차 · 사이클 번호가 달라 사이클 칸에 'v22·4'. v22는 교대 없는 FST-7에 꼬리표가 없었다 — 일반 ↔ FST-7이
    둘 다인 이름(앱 D.dual)은 그날 6세트 이상이면 FST-7로 본다. 꼬리표 비교는 '양손' · 괄호 · 가운뎃점을 뺀 글자로"""
    rows = _fill_reps(rows)
    st, dual = _start(), _dual()
    sess = OrderedDict()
    for r in sorted(rows, key=lambda r: (r["날짜"], int(r["세트"] or 0))):
        base, _, tag = r["종목"].partition(" [")
        sess.setdefault((r["날짜"], r["사이클"], r["일차"], base, tag.rstrip("]")), {})[int(r["세트"] or 0)] = r
    # 2026-12-19 v24 — 이름이 바뀐 종목(앱 D.histAlias: 새 이름 ← 옛 이름 + 옛 꼬리표)은 옛 기록을 새 이름 표로
    alias = {(o, _tagkey(t)): n for n, (o, t) in (_app_data().get("histAlias") or {}).items()}
    by_ex = OrderedDict()   # (이름, 꼬리표) → [(요일 | None = 옛 루틴, 세션)] 날짜순
    for (d, cyc, day, base, tag), sets in sess.items():
        if d < st and base in dual and "FST-7" not in tag and len(sets) >= 6:
            tag = f"{tag} · FST-7" if tag else "FST-7"
        if (base, _tagkey(tag)) in alias:
            base, tag = alias[(base, _tagkey(tag))], ""
        wd = None if d < st else _wd(day)
        cyc = f"{_era(d)}·{cyc}" if d < st and cyc else cyc
        by_ex.setdefault((base, _tagkey(tag)), []).append((wd, (d, cyc, tag, sets)))

    def make(base, wd, ss, ref):
        out = _calc(ss)
        tag = (out[-1] if out else ref)["tag"]
        return {"ex": base + (f" [{tag}]" if tag else ""), "base": base, "grip": tag, "ref": ref, "sess": out,
                "n": max(max(x["sets"]) for x in out + ([ref] if ref else [])), "summary": _summary(out),
                "days": [wd] if wd else [], "day": wd or GONE, "dlabel": _lab_txt(wd) if wd else "옛 루틴"}

    for (base, key), L in sorted(by_ex.items()):
        wds = set(block_days({"base": base, "grip": L[-1][1][2]})) | {w for w, _ in L if w}
        for wd in sorted(wds, key=_ord):
            rest = [(w, s) for w, s in L if w != wd]
            ref = None
            if rest:
                w, s = rest[-1]
                ref = dict(_calc([s])[0], why=_lab_txt(w) if w else "옛 루틴")
            yield make(base, wd, [s for w, s in L if w == wd], ref)
        old = [s for w, s in L if w is None]
        if old:
            yield make(base, None, old, None)


def _min(t):
    try:
        h, m = t.split(":")
        return int(h) * 60 + int(m)
    except (AttributeError, ValueError):
        return None


def sessions(rows):
    """날짜마다 실제 운동 시간 — 시각이 찍힌 세트의 첫 ~ 마지막. 첫 세트 전 웜업 · 마지막 세트 뒤는 안 들어간다"""
    by = OrderedDict()
    for r in sorted(rows, key=lambda r: r["날짜"]):
        by.setdefault((r["날짜"], r["일차"], r["사이클"]), []).append(r)
    st = _start()
    for (d, day, cyc), rs in by.items():
        if d < st:
            day = f"{_era(d)} {day}"
        ts = sorted(m for m in (_min(r["시각"]) for r in rs) if m is not None)
        if not ts:
            yield {"d": d, "day": day, "cyc": cyc, "n": len(rs), "nt": 0}
            continue
        span = ts[-1] - ts[0]
        if span < 0:   # 자정 넘김
            span += 24 * 60
        yield {"d": d, "day": day, "cyc": cyc, "n": len(rs), "nt": len(ts), "span": span,
               "a": f"{ts[0] // 60:02d}:{ts[0] % 60:02d}", "b": f"{ts[-1] // 60:02d}:{ts[-1] % 60:02d}"}


def _sess_line(x):
    nm = _lab_long(x["day"]) if str(x["day"]).isdigit() else f"{x['day']}일차"   # v24 = 날 이름 · 옛 판 = 'v23 2일차'
    head = f"{x['d']} · {nm} · {x['cyc'] or '-'}사이클 · {x['n']}세트"
    if not x["nt"]:
        return head + " — 시각 없음(2026-11-16 이전 기록)"
    miss = f" · 시각 없는 세트 {x['n'] - x['nt']}" if x["n"] > x["nt"] else ""
    return head + f" — {x['a']} ~ {x['b']} = {x['span']}분{miss}"


def cmd_time(a):
    want = set(_wd_days(_day_arg(a.day))) if a.day else set()
    ss = [x for x in sessions(load()) if not a.day or str(x["day"]) in want
          or (not str(x["day"]).isdigit() and str(x["day"]).split()[-1] == a.day)]
    timed = [x for x in ss if x["nt"]]
    for x in ss:
        if x["nt"] or a.all:
            print(_sess_line(x))
    if not timed:
        print("시각이 찍힌 기록이 아직 없다 — 앱 새 버전으로 기록한 날부터 나온다")
        return
    by = OrderedDict()
    for x in timed:      # 2026-12-19 v24 — v24 기록은 요일로 묶는다(1 · 8 · 15일차 = 월) · 옛 판은 'v23 2'처럼 일차 그대로
        by.setdefault(_wd(x["day"]) if str(x["day"]).isdigit() else f"{x['day']}일차", []).append(x["span"])
    key = lambda kv: ((0, _ord(kv[0])) if kv[0] in ORDER
                      else (1 if kv[0].startswith("v23") else 2, int(re.sub(r"\D", "", kv[0].split()[-1]) or 99)))
    print("\n평균 (첫 세트 ~ 마지막 세트): " + " · ".join(
        f"{_lab_txt(d) if d in ORDER else d} {sum(v) / len(v):.0f}분({len(v)}회)" for d, v in sorted(by.items(), key=key)))


def cmd_show(a):
    """--day N(일차 1~21) · --day 월 · --day 스트렝스월 = 그 요일 기록끼리(이름 + 꼬리표) + 참고 한 줄(다른 요일 · 옛 루틴의 가장 최근)"""
    allrows = load()
    rows = [r for r in allrows if not a.ex or a.ex in r["종목"]]
    bl = list(blocks(rows))
    bl = day_blocks(bl, a.day) if a.day else card_order(bl)
    if not bl:
        print("해당 기록 없음" + ("" if CSV.exists() else " — 세트기록.csv가 아직 없다"))
        return
    if a.day and not a.ex:
        st = _start()
        days = set(_wd_days(_day_arg(a.day)))
        timed = [x for x in sessions([r for r in allrows if r["일차"] in days and r["날짜"] >= st]) if x["nt"]]
        if timed:
            print("실제 운동 시간 (첫 세트 ~ 마지막 세트)")
            for x in timed:
                print("  " + _sess_line(x))
    for b in bl:
        n = b["n"]
        cw = max([6] + [_w(_cell(x)) for s in b["sess"] + ([b["ref"]] if b["ref"] else []) for x in s["sets"].values()])
        head = (_pad("날짜", 10) + _pad("사이클", 7) + "│ " + " ".join(_pad(f"{k}세트", cw) for k in range(1, n + 1))
                + " │ " + _pad("추정1RM", 8, True) + _pad("최고", 6, True) + _pad("총횟수", 8, True)
                + _pad("볼륨", 8, True) + " │ 지난번 대비")
        print()
        print(f"■ {b['dlabel']} · {b['base']}" + (f"  ‹{b['grip']}› — 같은 그립 · 방식끼리 비교" if b["grip"] else ""))
        print("  " + head)
        print("  " + "─" * _w(head))
        if b["ref"]:
            q = b["ref"]
            print("  " + _pad(q["dt"], 10) + _pad("참고", 7) + "│ "
                  + " ".join(_pad(_cell(q["sets"][k]) if k in q["sets"] else "·", cw) for k in range(1, n + 1))
                  + f" │ ← {q['why']}(비교 안 함)")
        prev = None
        for s in b["sess"]:
            cells = " ".join(_pad(_cell(s["sets"][k]) if k in s["sets"] else "·", cw) for k in range(1, n + 1))
            if prev:
                wcmp = (_arrow(s["top"], prev["top"], "kg") if s["d_top"] is not None
                        else "=" if not s["wtxt"] else s["wtxt"])
                e1c = _arrow(round(s["e1"], 1) if s["e1"] else None, round(prev["e1"], 1) if prev["e1"] else None)
                cmp = ((f"1RM {e1c} · " if s["e1"] and prev["e1"] else "")
                       + f"무게 {wcmp} · 횟수 {_arrow(s['tot'], prev['tot'])} · 볼륨 {_arrow(s['vol'], prev['vol'])}")
            else:
                cmp = "첫 기록"
            print("  " + _pad(s["dt"], 10) + _pad(s["cyc"], 7) + "│ " + cells + " │ "
                  + _pad(f"{s['e1']:.1f}" if s["e1"] else "-", 8, True)
                  + _pad(f"{s['top']:g}" if s["top"] is not None else "-", 6, True)
                  + _pad(str(s["tot"]) if s["tot"] is not None else "-", 8, True)
                  + _pad(f"{s['vol']:,.0f}" if s["vol"] else "-", 8, True) + " │ " + cmp)
            prev = s
        if b["summary"]:
            print("  " + b["summary"])


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("add")
    p.add_argument("file", nargs="?")
    p.set_defaults(fn=cmd_add)
    p = sub.add_parser("pull")
    p.set_defaults(fn=cmd_pull)
    p = sub.add_parser("time")
    p.add_argument("--day")
    p.add_argument("--all", action="store_true", help="시각 없는 옛 날짜도 보이기")
    p.set_defaults(fn=cmd_time)
    p = sub.add_parser("show")
    p.add_argument("--day")
    p.add_argument("--ex")
    p.set_defaults(fn=cmd_show)
    a = ap.parse_args()
    a.fn(a)
