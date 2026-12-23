# 홈쇼핑 편성 데이터 ↔ 엑셀 원본 ↔ 페이지 데이터
# 사용법: python scripts/homeshopping_excel.py
#   수집분(screen-days.json)을 엑셀에 더하고, 엑셀에서 고친 값을 읽어 시각화 시트와 페이지 데이터를 새로 만든다.
#   새 수집분이 없어도 된다(엑셀에서 값만 고친 뒤 반영할 때도 같은 명령).
#  - 사용자가 고친 칸과 추가한 열은 덮어쓰지 않는다. 고친 칸은 auto-values.json과 비교해 알아낸다.
#  - 볼드로 표시한 칸은 사용자가 확정한 값이다. 규칙이 바뀌어도 그대로 두고, 같은 상품의 다른 구성과 새 상품에 가장 먼저 적용한다.
#  - 열은 제목으로 찾으므로 순서를 바꾸거나 사이에 열을 넣어도 된다.
#  - 표준 열이 아닌 제목은 모두 '사용자 구분자'로 보고 페이지 필터로 내보낸다.
import json, os, re, shutil, subprocess, sys
from difflib import SequenceMatcher
from datetime import date, datetime, timedelta
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from homeshopping_rules import EXCLUDE, NOT_FOOD, brand_of, clean_name, guess, split_ing, stem
from homeshopping_viz import build

sys.stdout.reconfigure(encoding="utf-8")
DIR = os.environ.get("HS_DIR") or os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data", "homeshopping")
SRC, OUT = os.path.join(DIR, "screen-days.json"), os.path.join(DIR, "page-data.json")
XLSX = os.path.abspath(os.path.join(DIR, "homeshopping_health_food_raw.xlsx"))

CH = {"cjmall": "CJ온스타일", "cjmallplus": "CJ온스타일플러스", "immall": "공영쇼핑", "gsshop": "GS샵", "gsmyshop": "GS마이샵", "hnsmall": "홈앤쇼핑",
      "hmall": "현대홈쇼핑", "hmallplus": "현대홈쇼핑플러스샵", "kshop": "KT알파쇼핑", "kshopplus": "KT알파쇼핑플러스", "lotteimall": "롯데홈쇼핑",
      "lotteonetv": "롯데원티비", "nsmall": "NS홈쇼핑", "nsmallplus": "NS샵플러스", "ssgshop": "신세계쇼핑", "shopnt": "쇼핑엔티", "bshop": "SK스토아", "wshop": "W쇼핑"}

LIVE = {"CJ온스타일", "GS샵", "현대홈쇼핑", "롯데홈쇼핑", "NS홈쇼핑", "홈앤쇼핑", "공영쇼핑"}  # 생방송 TV홈쇼핑 7개사. 나머지는 T커머스
AUTO = os.path.join(DIR, "auto-values.json")  # 스크립트가 마지막에 쓴 상품 값. 엑셀과 다르면 사용자가 고친 것
CANCEL = "편성 취소·변경"

P_EDIT = ["상품명", "브랜드", "주요성분", "구분", "제외"]
P_COLS = ["상품번호"] + P_EDIT + ["방송횟수", "성분 근거", "원본 상품명"]
A_COLS = ["방송일", "시작", "종료", "상태", "방송 유형", "판매처", "상품명", "브랜드", "주요성분", "구분", "가격", "상품번호", "집계", "성분키"]
NEW_A = ["방송 유형", "집계", "성분키"]
LOOK = ["상품명", "브랜드", "주요성분", "구분"]
A_W = {"방송일": 12, "시작": 8, "종료": 8, "상태": 15, "방송 유형": 11, "판매처": 19, "상품명": 56, "브랜드": 16, "주요성분": 32, "구분": 18, "가격": 12, "상품번호": 10, "집계": 7, "성분키": 24}
SAMPLE = ["내 구분 1", "내 구분 2"]

F = "맑은 고딕"
HEAD, EDIT_H = PatternFill("solid", fgColor="E9E7E1"), PatternFill("solid", fgColor="FFE699")
EDIT = PatternFill("solid", fgColor="FFFBEA")
LINE = Border(bottom=Side(style="thin", color="DDD9CF"))


def headers(ws):
    return {str(c.value).strip(): c.column for c in ws[1] if c.value not in (None, "")}


def need(h, cols, sheet):
    miss = [c for c in cols if c not in h]
    if miss:
        sys.exit(f"'{sheet}' 시트에서 열 제목을 찾지 못했습니다: {', '.join(miss)}. 제목을 원래대로 되돌린 뒤 다시 실행해 주세요.")


def head(ws, names, edit, widths):
    for i, n in enumerate(names, 1):
        c = ws.cell(1, i, n)
        c.font, c.fill = Font(name=F, bold=True, size=10), EDIT_H if n in edit else HEAD
        c.alignment, c.border = Alignment(vertical="center"), LINE
        ws.column_dimensions[L(i)].width = widths.get(n, 16)
    ws.row_dimensions[1].height = 24


GUIDE = [("홈쇼핑 건강식품 로우 데이터", 1), ("출처: 홈쇼핑트렌드 편성표(trend.hsmoa-ad.com/schedule), 18개 채널, 분류 '식품 > 건강식품'", 0), ("", 0),
         ("시트", 1), ("시각화: 성분별 방송 횟수를 일·주차·월로 보고 주 판매처를 확인합니다. 노란 칸을 바꾸면 표와 그래프가 함께 바뀝니다.", 0),
         ("방송: 방송 한 건이 한 줄입니다. 상품: 고친 값이 저장되는 곳입니다. 집계: 그래프용 계산이라 손대지 않아도 됩니다.", 0), ("", 0),
         ("고치는 법", 1), ("'방송' 시트의 노란 제목 열(상품명, 브랜드, 주요성분, 구분)에 바로 적으면 됩니다. 한 줄만 고쳐도 다음 갱신 때 같은 상품의 모든 방송에 적용됩니다.", 0),
         ("'상품' 시트의 노란 칸을 고치면 갱신을 기다리지 않고 바로 적용됩니다.", 0),
         ("고친 브랜드·주요성분은 구성(박스 수 등)만 다른 상품과 앞으로 새로 들어올 방송에도 이어집니다.", 0),
         ("고친 칸을 볼드로 표시하면 확정한 값이 됩니다. 규칙이 바뀌어도 그대로 남고, 구성만 다른 상품과 새로 들어올 상품에 가장 먼저 적용됩니다. 값이 맞을 때 고치지 않고 볼드만 해도 됩니다.", 0),
         ("볼드는 직접 표시한 상품에만 남습니다. 따라서 볼드가 아닌 칸은 아직 확인 전인 자동 값입니다. 확정을 풀려면 '상품' 시트에서 볼드를 해제하세요.", 0),
         ("성분이 여러 개면 쉼표로 나눠 적으세요. 예: 콘드로이친, MBP(유단백추출물). 각각 1회로 셉니다.", 0),
         ("'상품' 시트의 '제외'에 Y를 넣으면 횟수와 페이지에서 빠집니다.", 0),
         ("새 구분자는 '상품'이나 '방송' 시트의 맨 오른쪽에 열을 추가하면 됩니다. 값이 있는 열은 페이지에 필터로 나타납니다.", 0),
         ("노란 제목이 아닌 열의 이름은 바꾸지 마세요. 정렬과 필터는 괜찮지만, 필터는 갱신할 때 풀립니다.", 0), ("", 0),
         ("반영", 1), ("엑셀을 저장하고 닫은 뒤 Claude에게 '엑셀 반영해줘'라고 말하면 됩니다. 새로 적은 성분 이름도 이때 '시각화'에 추가됩니다.", 0), ("", 0),
         ("세는 기준", 1), ("연달아 두 번 편성된 같은 상품은 2회로 셉니다.", 0),
         ("같은 채널, 같은 날짜와 시각에 브랜드와 성분이 같고 구성만 다른 상품은 1회로 셉니다('집계' 열이 0인 줄은 세지 않습니다).", 0),
         ("사은품 성분은 넣지 않고 메인상품 성분만 셉니다.", 0),
         ("라이브는 TV홈쇼핑 7개 채널(CJ온스타일, GS샵, 현대홈쇼핑, 롯데홈쇼핑, NS홈쇼핑, 홈앤쇼핑, 공영쇼핑), 나머지 11개 채널은 T커머스입니다.", 0),
         ("채널 단위의 구분입니다. 라이브 채널도 재방송을 내보낼 수 있지만 편성표에는 그 표시가 없습니다.", 0), ("", 0),
         ("데이터 읽는 법", 1), ("'성분 근거'가 '상품명'이 아니면 적힌 출처에서 확인한 값입니다. 알 수 없으면 '미확인'입니다.", 0),
         ("구분은 상품명으로 나눈 초안이며 식약처의 기능성 인정 여부를 뜻하지 않습니다.", 0),
         ("가격 0은 편성표에 가격이 없는 방송입니다. 편성표에서 사라진 예정 방송은 '편성 취소·변경'으로 남고 세지 않습니다.", 0)]


def guide(wb):
    if "사용법" in wb.sheetnames:
        del wb["사용법"]
    g = wb.create_sheet("사용법")
    for i, (t, b) in enumerate(GUIDE, 1):
        c = g.cell(i, 1, t)
        c.font, c.alignment = Font(name=F, bold=bool(b), size=14 if i == 1 else 11), Alignment(wrap_text=True, vertical="top")
    g.column_dimensions["A"].width = 120
    g.sheet_view.showGridLines = False


def create():
    wb = Workbook()
    p, a = wb.active, wb.create_sheet("방송")
    p.title = "상품"
    head(p, P_COLS + SAMPLE, P_EDIT + SAMPLE, {"상품번호": 10, "상품명": 58, "브랜드": 16, "주요성분": 34, "구분": 18, "제외": 8, "방송횟수": 10, "성분 근거": 22, "원본 상품명": 60})
    head(a, A_COLS, LOOK, A_W)
    p.freeze_panes, a.freeze_panes = "C2", "A2"
    return wb


def migrate(a):
    """방송 시트에 없는 표준 열을 넣고 필터를 푼다. 사용자가 추가한 열은 그대로 밀려난다."""
    h = headers(a)
    old = {n: a.column_dimensions[L(c)].width for n, c in h.items()}
    if any(c not in h for c in NEW_A):
        at = h["판매처"]
        a.insert_cols(at)
        a.cell(1, at, "방송 유형")
        at = headers(a)["상품번호"] + 1
        a.insert_cols(at, 2)
        a.cell(1, at, "집계"); a.cell(1, at + 1, "성분키")
    h = headers(a)
    for n, c in h.items():
        x = a.cell(1, c)
        if n in A_COLS:
            x.font, x.fill, x.border, x.alignment = Font(name=F, bold=True, size=10), EDIT_H if n in LOOK else HEAD, LINE, Alignment(vertical="center")
        a.column_dimensions[L(c)].width = old.get(n, A_W.get(n, 14))
    a.auto_filter.filterColumn = []
    a.auto_filter.sortState = None
    for d in a.row_dimensions.values():
        d.hidden = False
    return h


def put(ws, r, c, v, edit=False, fmt=None, bold=False):
    x = ws.cell(r, c, v)
    x.font = Font(name=F, size=10, bold=bold)
    if edit:
        x.fill = EDIT
    if fmt:
        x.number_format = fmt


S_ = lambda v: "" if v is None else str(v).strip()


def sync():
    db = json.load(open(SRC, encoding="utf8"))
    auto = json.load(open(AUTO, encoding="utf8")) if os.path.exists(AUTO) else {}
    if not os.path.exists(XLSX):
        wb, auto = create(), {}
    else:
        try:
            open(XLSX, "r+b").close()
        except PermissionError:
            sys.exit("엑셀 파일이 열려 있어 반영하지 못했습니다. 저장하고 닫은 뒤 다시 실행해 주세요.")
        shutil.copy2(XLSX, XLSX.replace(".xlsx", "_backup.xlsx"))  # 직전 상태 1개 보관
        wb = load_workbook(XLSX)
    p, a = wb["상품"], wb["방송"]
    ha, hp = migrate(a), headers(p)
    need(hp, P_COLS, "상품"); need(ha, A_COLS, "방송")
    extra_p = [n for n in hp if n not in P_COLS]

    # 1) 상품 줄과, 사용자가 고친 칸(스크립트가 마지막에 쓴 값과 다른 칸) 찾기
    row, ids, last = {}, {}, 0
    for r in range(2, p.max_row + 1):
        pid = p.cell(r, hp["상품번호"]).value
        if pid:
            row[pid] = r; ids[p.cell(r, hp["원본 상품명"]).value] = pid
            last = max(last, int(pid[1:]))
    edits = {}
    for pid, r in row.items():
        w = auto.get(pid)
        for k, n in enumerate(P_EDIT):
            v = S_(p.cell(r, hp[n]).value)
            if w and v != S_(w[k]) and (v or n == "제외"):
                edits.setdefault(pid, {})[n] = v
    # 방송 시트의 수식 자리에 직접 적은 값도 그 상품의 수정으로 본다
    direct = 0
    for r in range(2, a.max_row + 1):
        pid = a.cell(r, ha["상품번호"]).value
        if pid in row:
            for n in LOOK:
                v = S_(a.cell(r, ha[n]).value)
                if v and not v.startswith("="):
                    edits.setdefault(pid, {})[n] = v; direct += 1

    # 볼드 = 사용자가 확정한 칸. 지난번 볼드는 auto-values.json 여섯째 값에 적어 두고, '상품' 시트에서 볼드를 풀면 확정도 풀린다
    was = {pid: set(w[5].split(",")) if len(w) > 5 and w[5] else set() for pid, w in auto.items()}
    fixed = {pid: {n for n in P_EDIT if p.cell(r, hp[n]).font.b} for pid, r in row.items()}
    for r in range(2, a.max_row + 1):
        pid = a.cell(r, ha["상품번호"]).value
        if pid in row:
            fixed[pid] |= {n for n in LOOK if a.cell(r, ha[n]).font.b and n not in was.get(pid, ())}
    for pid, ns in fixed.items():
        for n in list(ns):
            v = edits.get(pid, {}).get(n, S_(p.cell(row[pid], hp[n]).value))
            if v in ("", "미확인") and n != "제외":
                ns.discard(n)
            else:
                edits.setdefault(pid, {})[n] = v

    # 2) 새 상품 번호
    r, np_ = max(row.values(), default=1) + 1, 0
    raw, brands = {}, {}
    for d in sorted(db):
        for i in db[d]["items"]:
            b = brand_of(i["nm"], i["b"])
            if b:
                x = brands.setdefault(i["nm"], {}); x[b] = x.get(b, 0) + 1
            if i["nm"] not in ids:
                last += 1; np_ += 1
                pid = ids[i["nm"]] = f"P{last:05d}"
                row[pid] = r; r += 1
    known = sorted({b for d in brands.values() for b in d if len(b) >= 3 and re.search(r"[가-힣]", b)}, key=len, reverse=True)
    for nm, pid in ids.items():
        raw[pid] = nm

    # 3) 값 정하기: 볼드·직접 수정 > 구성만 다른 상품의 볼드 > 구성만 다른 상품의 직접 수정 > 규칙 > 구성만 다른 상품의 값
    val, src, key = {}, {}, {}
    for pid, nm in raw.items():
        w = auto.get(pid)
        b = max(brands[nm], key=brands[nm].get) if nm in brands else next((k for k in known if k in nm.replace(" ", "")), w[1] if w else "미확인")
        ing, grp, s = guess(nm, b)
        val[pid] = {"상품명": clean_name(nm), "브랜드": b, "주요성분": ing, "구분": grp, "제외": "Y" if NOT_FOOD.search(nm) or EXCLUDE.search(nm) and ing in ("미확인", "PDRN") else ""}
        src[pid] = s
        k = stem(nm)
        key[pid] = (b, k) if len(k) >= 5 and k not in ("다이어트유산균", "프로다이어트유산균") else None
    # 행사 문구 때문에 이름이 조금 다른 같은 상품도 볼드 값을 따른다. 규칙이 낸 브랜드(와 그 칸의 값)가 같고 이름이 충분히 겹칠 때만, 볼드끼리 어긋나면 두지 않는다
    def alike(x, y, part):
        m = SequenceMatcher(None, x, y, False).find_longest_match(0, len(x), 0, len(y)).size
        return m >= 6 and m >= part * min(len(x), len(y))
    rule, near = {q: dict(v) for q, v in val.items()}, {}
    for n, part in (("브랜드", .6), ("주요성분", .8), ("구분", .8)):
        lead = [q for q in sorted(fixed) if n in fixed[q] and key.get(q)]
        for pid in raw:
            if key[pid] and n not in edits.get(pid, {}):
                v = {edits[q][n] for q in lead if key[q][0] == key[pid][0] and rule[q][n] == rule[pid][n] and alike(key[q][1], key[pid][1], part)}
                if len(v) == 1:
                    near.setdefault(pid, {})[n] = v.pop()
    fam = {}
    for pid in sorted(raw):
        if key[pid]:
            fam.setdefault(key[pid], []).append(pid)
    spread = 0
    for g in fam.values():
        for n in ("브랜드", "주요성분", "구분"):
            ed = [edits[q][n] for q in g if n in fixed.get(q, ())] or [edits[q][n] for q in g if n in edits.get(q, {})]
            ok = [val[q][n] for q in g if val[q][n] not in ("미확인", "기타")]
            for q in g:
                if ed:
                    if n not in edits.get(q, {}):
                        spread += val[q][n] != ed[-1]
                        val[q][n] = ed[-1]
                        if n == "주요성분":
                            src[q] = "직접 확정·수정한 같은 상품의 값"
                elif ok and val[q][n] == "미확인" and len(set(ok)) == 1:
                    val[q][n] = ok[0]
                    if n == "주요성분":
                        src[q] = "구성만 다른 상품의 값"
    for pid, d in near.items():
        for n, v in d.items():
            if val[pid][n] == rule[pid][n] and v != val[pid][n]:
                val[pid][n] = v; spread += 1
                if n == "주요성분":
                    src[pid] = "직접 확정·수정한 같은 상품의 값"
    out = {}
    cc = L(ha["상품번호"])
    for pid, rr in row.items():
        if pid not in raw:
            continue
        bf = fixed.get(pid, set())
        out[pid] = [val[pid][n] for n in P_EDIT] + [",".join(n for n in P_EDIT if n in bf)]
        for n, v in edits.get(pid, {}).items():
            val[pid][n] = v
            if n == "주요성분":
                src[pid] = "직접 확정(볼드)" if n in bf else "직접 수정"
        isnew = not p.cell(rr, hp["상품번호"]).value
        for n in P_EDIT:
            put(p, rr, hp[n], val[pid][n] or None, True, bold=n in bf)
        put(p, rr, hp["성분 근거"], src[pid] or None)
        put(p, rr, hp["방송횟수"], f"=COUNTIF('방송'!${cc}:${cc},{L(hp['상품번호'])}{rr})")
        if isnew:
            put(p, rr, hp["상품번호"], pid); put(p, rr, hp["원본 상품명"], raw[pid])
            sib = next((q for q in fam.get(key[pid], []) if q != pid and p.cell(row[q], hp["상품번호"]).value), None)
            for n in extra_p:  # 내 구분도 구성만 다른 상품에서 이어받는다
                put(p, rr, hp[n], p.cell(row[sib], hp[n]).value if sib else None, True)

    # 4) 방송: (방송일, 시작, 판매처, 상품번호)가 같으면 같은 방송
    want = {}
    for d in db:
        for i in db[d]["items"]:
            want[(d, i["s"], CH.get(i["ch"], i["ch"]), ids[i["nm"]])] = i
    ref = lambda col, rr: f"INDEX('상품'!${L(hp[col])}:${L(hp[col])},MATCH(${cc}{rr},'상품'!${L(hp['상품번호'])}:${L(hp['상품번호'])},0))"
    state = lambda rr: f"=IF({L(ha['방송일'])}{rr}+TIMEVALUE({L(ha['시작'])}{rr})>NOW(),\"예정\",\"지난 방송\")"
    lines, have, gone, end = [], set(), 0, 1
    for rr in range(2, a.max_row + 1):
        if not a.cell(rr, ha["상품번호"]).value:
            continue
        end = rr
        d = a.cell(rr, ha["방송일"]).value
        k = (d.strftime("%Y-%m-%d") if hasattr(d, "strftime") else str(d)[:10], a.cell(rr, ha["시작"]).value, a.cell(rr, ha["판매처"]).value, a.cell(rr, ha["상품번호"]).value)
        have.add(k); lines.append((rr, k, k not in want and k[0] in db))
    fresh = sorted(k for k in want if k not in have)
    lines += [(end + 1 + n, k, False) for n, k in enumerate(fresh)]
    seen = set()
    for rr, k, off in lines:
        i, pid = want.get(k), k[3]
        if k not in have:
            put(a, rr, ha["방송일"], date.fromisoformat(k[0]), fmt="yyyy-mm-dd")
            for n, v in (("시작", k[1]), ("판매처", k[2]), ("상품번호", pid)):
                put(a, rr, ha[n], v)
        if i:
            put(a, rr, ha["종료"], i["e"])
            if i["p"] or k not in have:
                put(a, rr, ha["가격"], i["p"], fmt='#,##0;-#,##0;"-"')
        gone += off
        put(a, rr, ha["상태"], CANCEL if off else state(rr))
        put(a, rr, ha["방송 유형"], "라이브" if k[2] in LIVE else "T커머스" if k[2] in CH.values() else "확인 필요")
        for n in LOOK:
            put(a, rr, ha[n], f'=IFERROR({ref(n, rr)}&"","")', bold=n in fixed.get(pid, ()))
        slot = (k[0], k[1], k[2], val[pid]["브랜드"], ",".join(sorted(split_ing(val[pid]["주요성분"])))) if pid in val else k
        one = 0 if off or slot in seen else 1
        if not off and val.get(pid, {}).get("제외", "").upper() != "Y":
            seen.add(slot)
        put(a, rr, ha["집계"], f'=IF(IFERROR({ref("제외", rr)},"")="Y",0,{one})')
        put(a, rr, ha["성분키"], f'="|"&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({L(ha["주요성분"])}{rr}," ",""),",","|"),"/","|"),"+","|")&"|"')
    lastrow = end + len(fresh)
    p.auto_filter.ref, a.auto_filter.ref = f"A1:{L(p.max_column)}{max(row.values())}", f"A1:{L(a.max_column)}{lastrow}"
    p.data_validations.dataValidation = [x for x in p.data_validations.dataValidation if x.formula1 != '"Y"']
    dv = DataValidation(type="list", formula1='"Y"', allow_blank=True)
    p.add_data_validation(dv); dv.add(f"{L(hp['제외'])}2:{L(hp['제외'])}{max(row.values()) + 2000}")

    # 5) 시각화
    cnt = {}
    for rr, k, off in lines:
        if not off and val.get(k[3], {}).get("제외", "").upper() != "Y":
            for x in split_ing(val[k[3]]["주요성분"]):
                cnt[x] = cnt.get(x, 0) + 1
    cnt.pop("미확인", None)
    build(wb, sorted(cnt, key=lambda x: (-cnt[x], x)), sorted({k[0] for _, k, _ in lines}), ha, lastrow)
    guide(wb)
    wb._sheets = [wb[n] for n in ("시각화", "방송", "사용법", "상품", "집계")] + [w for w in wb.worksheets if w.title not in ("시각화", "방송", "사용법", "상품", "집계")]
    wb.active = 0
    for w in wb.worksheets:
        w.sheet_view.tabSelected = w.title == "시각화"
    try:
        wb.save(XLSX)
    except PermissionError:
        sys.exit("엑셀 파일이 열려 있어 저장하지 못했습니다. 저장하고 닫은 뒤 다시 실행해 주세요.")
    json.dump(out, open(AUTO, "w", encoding="utf8"), ensure_ascii=False)
    recalc()
    unk = [q for q in val if val[q]["주요성분"] == "미확인" and val[q]["제외"].upper() != "Y"]
    print(f"엑셀: 상품 {last}개(새로 {np_}), 방송 {len(lines)}건(새로 {len(fresh)}), 취소·변경 {gone}건, 성분 {len(cnt)}종, 성분 미확인 상품 {len(unk)}개")
    nob = [q for q in val if val[q]["브랜드"] == "미확인" and val[q]["제외"].upper() != "Y"]
    print(f"볼드로 확정한 칸 {sum(map(len, fixed.values()))}개(상품 {sum(1 for v in fixed.values() if v)}개), 브랜드 미확인 상품 {len(nob)}개")
    print(f"직접 수정한 상품 {len(edits)}개(방송 시트에 적은 칸 {direct}개), 구성만 다른 상품에 이어 적용 {spread}칸 → {XLSX}")


def recalc():
    """수식 결과를 파일에 저장해 두려고 설치된 엑셀로 한 번 열어 계산한다"""
    ps = ("$ErrorActionPreference='Stop';$x=New-Object -ComObject Excel.Application;$x.Visible=$false;$x.DisplayAlerts=$false;"
          "try{$w=$x.Workbooks.Open($env:HS_XLSX);$x.CalculateFull();$w.Save();$w.Close($false)}finally{$x.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)}")
    q = subprocess.run(["powershell", "-NoProfile", "-Command", ps], env={**os.environ, "HS_XLSX": XLSX}, capture_output=True, timeout=170)
    if q.returncode:
        print("주의: 엑셀 계산을 저장하지 못했습니다. 파일을 엑셀에서 한 번 열고 저장하면 됩니다.", q.stderr.decode("cp949", "replace")[:200])


def export():
    wb = load_workbook(XLSX, data_only=True, read_only=True)
    ps, as_ = list(wb["상품"].iter_rows(values_only=True)), list(wb["방송"].iter_rows(values_only=True))
    idx = lambda row: {str(v).strip(): n for n, v in enumerate(row) if v not in (None, "")}
    hp, ha = idx(ps[0]), idx(as_[0])
    need(hp, P_COLS, "상품"); need(ha, A_COLS, "방송")
    txt = lambda v: "" if v is None else (v.strftime("%Y-%m-%d") if hasattr(v, "strftime") else str(int(v)) if isinstance(v, float) and v == int(v) else str(v)).strip()
    cols = []  # 값이 하나라도 있는 사용자 구분자
    for sheet, h, std, rows in (("p", hp, P_COLS, ps), ("a", ha, A_COLS, as_)):
        for n, c in h.items():
            if n not in std and any(txt(x[c]) for x in rows[1:] if c < len(x)):
                cols.append({"name": n, "on": sheet, "c": c})
    prod, pos, skip, raw = [], {}, 0, {}
    for x in ps[1:]:
        pid = txt(x[hp["상품번호"]])
        if not pid:
            continue
        if txt(x[hp["제외"]]).upper() == "Y":
            skip += 1; continue
        pos[pid] = len(prod); raw[pid] = txt(x[hp["원본 상품명"]])
        prod.append([txt(x[hp["상품명"]]), txt(x[hp["브랜드"]]) or "미확인", txt(x[hp["주요성분"]]) or "미확인", txt(x[hp["구분"]]) or "기타"] + [txt(x[c["c"]]) for c in cols if c["on"] == "p"])
    # 상품 페이지 주소: 그 방송의 것, 없으면 같은 채널에서 같은 상품의 최근 것
    url, near, days = {}, {}, json.load(open(SRC, encoding="utf8"))
    for d in sorted(days):
        for i in days[d]["items"]:
            if i.get("u"):
                c = CH.get(i["ch"], i["ch"]); url[(d, i["s"], c, i["nm"].strip())] = near[(c, i["nm"].strip())] = i["u"]
    ch, air, link = [], [], []
    for x in as_[1:]:
        pid = txt(x[ha["상품번호"]])
        if pid not in pos or txt(x[ha["상태"]]).startswith("편성 취소"):
            continue
        c = txt(x[ha["판매처"]])
        if c not in ch:
            ch.append(c)
        air.append([txt(x[ha["방송일"]]), txt(x[ha["시작"]]), txt(x[ha["종료"]]), ch.index(c), pos[pid], int(x[ha["가격"]] or 0), int(x[ha["집계"]] or 0)] + [txt(x[k["c"]]) for k in cols if k["on"] == "a"])
        d_, s_, nm_ = air[-1][0], air[-1][1], raw[pid]
        link.append(url.get((d_, s_, c, nm_)) or near.get((c, nm_), ""))
    dup = sum(1 for x in as_[1:] if txt(x[ha["상품번호"]]) in pos and txt(x[ha["집계"]]) == "0" and not txt(x[ha["상태"]]).startswith("편성 취소"))
    if dup:
        print(f"주의: 같은 시각에 구성만 다른 방송 {dup}건은 횟수에서 뺐습니다.")
    order = sorted(range(len(air)), key=lambda k: (air[k][0], air[k][1]))
    air, link = [air[k] for k in order], [link[k] for k in order]
    urls = sorted({u for u in link if u}); at_ = {u: k for k, u in enumerate(urls)}  # air 와 같은 순서의 번호(-1: 주소 없음)
    at = max((v["at"] for v in json.load(open(SRC, encoding="utf8")).values()), default="")
    kst = (datetime.fromisoformat(at.replace("Z", "+00:00")) + timedelta(hours=9)).strftime("%Y-%m-%d %H:%M") if at else ""
    json.dump({"at": kst, "ch": ch, "live": [int(c in LIVE) for c in ch], "pcols": [c["name"] for c in cols if c["on"] == "p"], "acols": [c["name"] for c in cols if c["on"] == "a"], "prod": prod, "air": air, "urls": urls, "link": [at_.get(u, -1) for u in link]},
              open(OUT, "w", encoding="utf8"), ensure_ascii=False, separators=(",", ":"))
    print(f"페이지 데이터: 상품 {len(prod)}개(제외 {skip}), 방송 {len(air)}건(상품 주소 {sum(1 for u in link if u)}건), 채널 {len(ch)}곳, 사용자 구분자: {', '.join(c['name'] for c in cols) or '없음'}")


if __name__ == "__main__":
    sync()
    export()
