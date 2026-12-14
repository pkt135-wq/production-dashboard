"""검산: make_dashboard.py 와 다른 방법으로 다시 계산해 docs/index.html 숫자와 비교한다.

사용법:  python 도구/verify_dashboard.py 2026-11-24

- 엑셀은 openpyxl 없이 xlsx(zip) 안의 XML 을 직접 읽는다 (읽기 전용).
- 계산 로직도 make_dashboard.py 를 가져다 쓰지 않고 새로 짠다.
- 화면 숫자는 docs/index.html 에서 글자로 뽑아낸다.
"""

import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from html import unescape
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "p": "http://schemas.openxmlformats.org/package/2006/relationships"}


# ---------- 엑셀 XML 직접 읽기 ----------

def col_index(ref):
    letters = re.match(r"[A-Z]+", ref).group()
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1


def xlsx_rows(filename, sheet_name=None):
    with zipfile.ZipFile(DATA / filename) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{NS['m']}}}t")))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        target = {r.get("Id"): r.get("Target") for r in rels.findall("p:Relationship", NS)}
        sheets = wb.find("m:sheets", NS).findall("m:sheet", NS)
        sh = next(s for s in sheets if s.get("name") == sheet_name) if sheet_name else sheets[0]
        path = target[sh.get(f"{{{NS['r']}}}id")].lstrip("/")
        path = path if path.startswith("xl/") else "xl/" + path
        root = ET.fromstring(z.read(path))
    table = []
    for row in root.iter(f"{{{NS['m']}}}row"):
        vals = {}
        for c in row.findall("m:c", NS):
            t, v = c.get("t"), c.find("m:v", NS)
            if t == "s":
                val = shared[int(v.text)]
            elif t == "inlineStr":
                val = "".join(x.text or "" for x in c.iter(f"{{{NS['m']}}}t"))
            elif v is None:
                val = None
            elif t in ("str", "b"):
                val = v.text
            else:
                val = float(v.text)
            vals[col_index(c.get("r"))] = val
        width = max(vals) + 1 if vals else 0
        table.append([vals.get(i) for i in range(width)])
    head = table[0]
    return [{h: (r[i] if i < len(r) else None) for i, h in enumerate(head)} for r in table[1:]
            if any(x not in (None, "") for x in r)]


# ---------- 다시 계산 ----------

def recompute(day):
    prod = [r for r in xlsx_rows("생산실적_2026-11.xlsx") if str(r["일자"]).startswith(day)]
    qual = {r["로트번호"]: r["판정"] for r in xlsx_rows("품질검사_2026-11.xlsx", "검사결과")}
    defects = xlsx_rows("불량이력_2026-11.xlsx")
    all_lots = {r["로트번호"] for r in xlsx_rows("생산실적_2026-11.xlsx")}

    # 이상값 판정: 순서대로 보며 처음 본 로트만 인정
    good, bad = {}, []
    for r in prod:
        lot, q, p = r["로트번호"], r["생산량(톤)"], r["계획량(톤)"]
        if lot in good or lot in {b for b, _ in bad}:
            bad.append((lot, "중복"))
        elif q in (None, ""):  # 빈칸이 '글자 없는 문자 칸'으로 저장된 경우도 있음
            bad.append((lot, "빈칸"))
        elif q > p * 1.5:
            bad.append((lot, "150%초과"))
        else:
            good[lot] = r

    out = {}
    for line in sorted({r["라인"] for r in prod}) + ["전체"]:
        rs = [r for r in good.values() if line == "전체" or r["라인"] == line]
        lots = {r["로트번호"] for r in rs}
        plan = sum(r["계획량(톤)"] for r in rs)
        qty = sum(r["생산량(톤)"] for r in rs)
        judged = [qual[l] for l in lots if l in qual]
        dw = sum(d["불량중량(톤)"] for d in defects if d["로트번호"] in lots)
        out[line] = {
            "로트": len(rs), "계획량": round(plan, 2), "생산량": round(qty, 2),
            "달성률": round(qty / plan * 100, 1),
            "합격/검사": f"{judged.count('합격')} / {len(judged)}",
            "합격률": round(judged.count("합격") / len(judged) * 100, 1),
            "불량중량": round(dw, 2), "불량률": round(dw / qty * 100, 2),
            "비가동": int(sum(r["비가동(분)"] for r in rs)),
        }
    no_insp = [l for l in good if l not in qual]
    orphan = [d["로트번호"] for d in defects
              if d["로트번호"] not in all_lots and str(d["발생일시"]).startswith(day)]
    check_lots = sorted([b for b, _ in bad] + no_insp + orphan)
    return out, check_lots


# ---------- 화면(HTML)에서 숫자 뽑기 ----------

def text(s):
    return unescape(re.sub(r"<[^>]+>", "", s)).replace("⚠", "").strip()


def screen_numbers():
    h = (ROOT / "docs" / "index.html").read_text(encoding="utf-8")
    keys = ["로트", "계획량", "생산량", "달성률", "합격/검사", "합격률", "불량중량", "불량률", "비가동"]
    body = re.search(r"<h2>라인별 현황</h2>.*?<tbody>(.*?)</tbody>", h, re.S).group(1)
    table = {}
    for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", body, re.S):
        name = text(re.search(r"<th>(.*?)</th>", tr).group(1))
        cells = [text(c).replace("%", "").replace(",", "") for c in re.findall(r"<td[^>]*>(.*?)</td>", tr, re.S)]
        table[name] = dict(zip(keys, cells))
    cards = dict(re.findall(r'<div class="card-label">(.*?)</div><div class="card-value">(.*?)</div>', h))
    cards = {k: text(v).replace("톤", "").replace("%", "").replace(",", "") for k, v in cards.items()}
    sec = re.search(r'<section id="checks">.*?<tbody>(.*?)</tbody>', h, re.S).group(1)
    check_lots = sorted(re.findall(r"<td class='mono'>(.*?)</td>", sec))
    return table, cards, check_lots


def same(a, b):
    try:
        return abs(float(a) - float(b)) < 1e-9
    except (TypeError, ValueError):
        return str(a) == str(b)


if __name__ == "__main__":
    day = sys.argv[1] if len(sys.argv) > 1 else "2026-11-24"
    mine, my_checks = recompute(day)
    table, cards, sc_checks = screen_numbers()

    fails, n = [], 0
    for line, vals in mine.items():
        for k, v in vals.items():
            n += 1
            got = table.get(line, {}).get(k)
            fmt = f"{v:.1f}" if k in ("달성률", "합격률") else f"{v:.2f}" if isinstance(v, float) else str(v)
            if not same(fmt, got):
                fails.append(f"표 {line} {k}: 검산 {fmt} / 화면 {got}")
    for label, key, nd in [("전체 생산량", "생산량", 2), ("달성률", "달성률", 1),
                           ("합격률", "합격률", 1), ("불량률", "불량률", 2)]:
        n += 1
        want = f"{mine['전체'][key]:.{nd}f}"
        if not same(want, cards.get(label)):
            fails.append(f"카드 {label}: 검산 {want} / 화면 {cards.get(label)}")
    n += 1
    if my_checks != sc_checks:
        fails.append(f"확인 필요 로트: 검산 {my_checks} / 화면 {sc_checks}")
    n += 1
    if re.search(r"(src|href)=[\"']?(https?:)?//", (ROOT / "docs" / "index.html").read_text(encoding="utf-8")):
        fails.append("외부 링크 발견")

    print(f"검산 항목 {n}개, 불일치 {len(fails)}개")
    for line, vals in mine.items():
        print(f"  {line}: {vals}")
    print(f"  확인 필요 로트: {my_checks}")
    for f in fails:
        print("  ✘", f)
    sys.exit(1 if fails else 0)
