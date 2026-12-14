"""생산·품질 하루 현황 대시보드 만들기

사용법:  python 도구/make_dashboard.py 2026-11-24

- 데이터/ 의 엑셀은 읽기만 한다 (수정하지 않음).
- 이상값은 고치지 않고, 합계에서 빼고 '데이터 확인 필요' 목록에 원래 값 그대로 남긴다.
"""

import html
import sys
from datetime import datetime
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"

PROD_FILE = "생산실적_2026-11.xlsx"
QUAL_FILE = "품질검사_2026-11.xlsx"
QUAL_SHEET = "검사결과"
DEFECT_FILE = "불량이력_2026-11.xlsx"
STD_FILE = "관리기준.xlsx"

MAX_ACHIEVE = 150  # 로트 달성률이 이 값(%)을 넘으면 이상값


# ---------- 1. 엑셀 읽기 ----------

def read_sheet(filename, sheet=None):
    """엑셀 시트를 [{열이름: 값}, ...] 목록으로 읽는다 (읽기 전용)."""
    wb = openpyxl.load_workbook(DATA / filename, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    header = [str(h).strip() for h in rows[0]]
    return [dict(zip(header, r)) for r in rows[1:] if any(v is not None for v in r)]


def is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def pct(a, b):
    """a ÷ b × 100. 분모가 0이면 None."""
    return a / b * 100 if b else None


# ---------- 2. 집계 ----------

def aggregate(day):
    prod_all = read_sheet(PROD_FILE)
    qual_all = read_sheet(QUAL_FILE, QUAL_SHEET)
    defects_all = read_sheet(DEFECT_FILE)
    standards = {r["라인"]: r for r in read_sheet(STD_FILE)}

    days = {str(r["일자"])[:10] for r in prod_all}
    if day not in days:
        raise SystemExit(f"[오류] 생산실적에 {day} 데이터가 없습니다. "
                         f"가능한 날짜: {min(days)} ~ {max(days)}")

    all_lots = {r["로트번호"] for r in prod_all}
    qual_by_lot = {r["로트번호"]: r for r in qual_all}
    lines = sorted(standards)

    checks = []   # 데이터 확인 필요 목록
    valid = []    # 집계 대상 로트
    seen = set()

    # 2-1. 기준일 생산실적에서 이상값 걸러내기
    for r in (r for r in prod_all if str(r["일자"])[:10] == day):
        lot, plan, qty = r["로트번호"], r["계획량(톤)"], r["생산량(톤)"]
        base = {"로트번호": lot, "라인": r["라인"], "계획량": plan, "생산량": qty}
        if lot in seen:
            checks.append({**base, "사유": "같은 로트 중복 (두 번째 줄 제외)"})
            continue
        seen.add(lot)
        if qty is None or qty == "":
            checks.append({**base, "사유": "생산량 빈칸", "강조": True})
        elif not is_number(qty) or not is_number(plan):
            checks.append({**base, "사유": "숫자가 아닌 값", "강조": True})
        elif qty < 0:
            checks.append({**base, "사유": "생산량 음수", "강조": True})
        elif plan and pct(qty, plan) > MAX_ACHIEVE:
            checks.append({**base, "사유": f"달성률 {pct(qty, plan):,.0f}% (150% 초과)", "강조": True})
        else:
            valid.append(r)

    valid_lots = {r["로트번호"]: r for r in valid}
    excluded_lots = {c["로트번호"] for c in checks}

    # 2-2. 검사 기록 없는 로트
    for r in valid:
        if r["로트번호"] not in qual_by_lot:
            checks.append({"로트번호": r["로트번호"], "라인": r["라인"],
                           "계획량": r["계획량(톤)"], "생산량": r["생산량(톤)"],
                           "사유": "품질검사 기록 없음 (합격률 분모에서 제외)"})

    # 2-3. 불량이력: 로트번호로 생산실적에 연결
    day_defects = []
    for d in defects_all:
        lot = d["로트번호"]
        if lot in valid_lots:
            day_defects.append(d)
        elif lot not in all_lots and str(d["발생일시"])[:10] == day:
            checks.append({"로트번호": lot, "라인": d["라인"], "계획량": None,
                           "생산량": None, "해당없음": True,
                           "사유": f"생산실적에 없는 로트의 불량 ({d['불량유형']} "
                                   f"{d['불량중량(톤)']}톤, 합계 제외)"})
        elif lot in excluded_lots:
            checks.append({"로트번호": lot, "라인": d["라인"], "계획량": None,
                           "생산량": None, "해당없음": True,
                           "사유": f"이상값 로트의 불량 ({d['불량유형']} "
                                   f"{d['불량중량(톤)']}톤, 합계 제외)"})

    # 2-4. 라인별 집계
    def summarize(rows, defects):
        plan = sum(r["계획량(톤)"] for r in rows)
        qty = sum(r["생산량(톤)"] for r in rows)
        inspected = [qual_by_lot[r["로트번호"]] for r in rows if r["로트번호"] in qual_by_lot]
        passed = sum(1 for q in inspected if q["판정"] == "합격")
        defect_t = sum(d["불량중량(톤)"] for d in defects)
        return {
            "로트수": len(rows), "계획량": plan, "생산량": qty,
            "달성률": pct(qty, plan),
            "검사수": len(inspected), "합격수": passed,
            "합격률": pct(passed, len(inspected)),
            "불량중량": defect_t, "불량률": pct(defect_t, qty),
            "비가동": sum(r["비가동(분)"] or 0 for r in rows),
        }

    by_line = {}
    for ln in lines:
        rows = [r for r in valid if r["라인"] == ln]
        lots = {r["로트번호"] for r in rows}
        by_line[ln] = summarize(rows, [d for d in day_defects if d["로트번호"] in lots])
    total = summarize(valid, day_defects)

    # 2-5. 관리기준 이탈 (기준값과 같으면 정상)
    breaches = []
    for ln in lines:
        s, std = by_line[ln], standards[ln]
        if s["달성률"] is not None and s["달성률"] < std["목표달성률(%)"]:
            breaches.append({"대상": ln, "항목": "달성률",
                             "값": f"{s['달성률']:.1f}%", "기준": f"{std['목표달성률(%)']}% 이상"})
        if s["합격률"] is not None and s["합격률"] < std["목표합격률(%)"]:
            breaches.append({"대상": ln, "항목": "합격률",
                             "값": f"{s['합격률']:.1f}%", "기준": f"{std['목표합격률(%)']}% 이상"})
        if s["불량률"] is not None and s["불량률"] > std["불량률관리한계(%)"]:
            breaches.append({"대상": ln, "항목": "불량률",
                             "값": f"{s['불량률']:.1f}%", "기준": f"{std['불량률관리한계(%)']}% 이하"})
    for r in valid:
        limit = standards[r["라인"]]["비가동사유필수(분)"]
        if (r["비가동(분)"] or 0) >= limit and not (r["비가동사유"] or "").strip():
            breaches.append({"대상": f"{r['라인']} {r['로트번호']}", "항목": "비가동사유 누락",
                             "값": f"{r['비가동(분)']}분, 사유 빈칸", "기준": f"{limit}분 이상이면 사유 필수"})

    return {"기준일": day, "전체": total, "라인별": by_line,
            "관리기준": standards, "이탈": breaches, "확인필요": checks}


# ---------- 3. 터미널 출력 (2단계 확인용) ----------

def f(v, unit="", nd=1):
    return "-" if v is None else f"{v:,.{nd}f}{unit}"


def print_summary(res):
    t = res["전체"]
    print(f"\n■ 기준일 {res['기준일']}")
    print(f"  전체 생산량 {f(t['생산량'], '톤', 2)} | 달성률 {f(t['달성률'], '%')} | "
          f"합격률 {f(t['합격률'], '%')} | 불량률 {f(t['불량률'], '%', 2)}")
    print("\n■ 라인별")
    print("  라인       로트 계획량  생산량  달성률  검사 합격 합격률  불량t 불량률 비가동")
    for ln, s in res["라인별"].items():
        print(f"  {ln}  {s['로트수']:>3} {s['계획량']:>7.2f} {s['생산량']:>7.2f} "
              f"{f(s['달성률'], '%'):>7} {s['검사수']:>4} {s['합격수']:>4} "
              f"{f(s['합격률'], '%'):>6} {s['불량중량']:>5.2f} {f(s['불량률'], '%', 2):>6} "
              f"{s['비가동']:>4}분")
    print("\n■ 관리기준 이탈")
    for b in res["이탈"] or [{"대상": "없음", "항목": "", "값": "", "기준": ""}]:
        print(f"  - {b['대상']} {b['항목']} {b['값']} (기준 {b['기준']})")
    print("\n■ 데이터 확인 필요")
    for c in res["확인필요"]:
        print(f"  - {c['로트번호']} {c['라인']} 계획량={c['계획량']} 생산량={c['생산량']} → {c['사유']}")


# ---------- 4. HTML 만들기 (파일 하나, 외부 링크 없음) ----------

def esc(v):
    return html.escape("" if v is None else str(v))


def raw(v):
    """이상값을 원래 모양 그대로 보여 주기 (빈칸은 '(빈칸)')."""
    return "(빈칸)" if v is None or v == "" else esc(v)


def cellval(c, key):
    """확인 필요 표의 칸: 생산실적에 없는 로트는 '해당 없음', 나머지는 원래 값."""
    return '<span class="na">해당 없음</span>' if c.get("해당없음") else raw(c[key])


def bar_chart(title, items, limit, limit_label, bad, unit="%", nd=1):
    """가로 막대 SVG. items=[(라인, 값)], 0부터 시작, 기준선은 점선."""
    W, row_h, left, right, top = 560, 46, 86, 104, 30
    H = top + row_h * len(items) + 26
    vmax = max([limit] + [v for _, v in items if v is not None]) * 1.15
    vmax = 100 if unit == "%" and limit > 50 and vmax < 100 else vmax
    x = lambda v: left + (W - left - right) * v / vmax
    out = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="{esc(title)}" class="chart">']
    # 눈금
    step = 25 if vmax >= 60 else (2 if vmax <= 12 else 5)
    t = 0
    while t <= vmax:
        out.append(f'<line x1="{x(t):.1f}" x2="{x(t):.1f}" y1="{top - 6}" y2="{H - 22}" class="grid"/>'
                   f'<text x="{x(t):.1f}" y="{H - 6}" class="tick" text-anchor="middle">{t}{unit}</text>')
        t += step
    for i, (name, v) in enumerate(items):
        y = top + i * row_h
        out.append(f'<text x="{left - 12}" y="{y + 21}" class="lab" text-anchor="end">{esc(name)}</text>')
        if v is None:
            out.append(f'<text x="{left + 6}" y="{y + 21}" class="val">값 없음</text>')
            continue
        w = max(x(v) - left, 2)
        is_bad = bad(v)
        tip = f"{name} {v:.{nd}f}{unit} (기준 {limit_label})"
        out.append(f'<g class="bar{" bad" if is_bad else ""}" tabindex="0"><title>{esc(tip)}</title>'
                   f'<rect x="{left - 4}" y="{y}" width="{W - left}" height="{row_h - 8}" class="hit"/>'
                   f'<path d="M{left},{y + 6} h{w - 4:.1f} a4,4 0 0 1 4,4 v{row_h - 28} a4,4 0 0 1 -4,4 '
                   f'h-{w - 4:.1f} z" class="fill"/>'
                   f'<text x="{W - 4}" y="{y + 21}" class="val" text-anchor="end">'
                   f'{"⚠ " if is_bad else ""}{v:.{nd}f}{unit}</text></g>')
    lx = x(limit)
    out.append(f'<line x1="{lx:.1f}" x2="{lx:.1f}" y1="{top - 10}" y2="{H - 22}" class="limit"/>'
               f'<text x="{lx:.1f}" y="{top - 14}" class="limit-lab" text-anchor="middle">기준 {esc(limit_label)}</text>')
    out.append("</svg>")
    return "".join(out)


def render_html(res):
    t, lines, std = res["전체"], res["라인별"], res["관리기준"]
    first = next(iter(std.values()))
    checks, breaches = res["확인필요"], res["이탈"]
    breach_lines = {(b["대상"], b["항목"]) for b in breaches}

    def card(label, value, sub="", cls=""):
        return (f'<div class="card {cls}"><div class="card-label">{label}</div>'
                f'<div class="card-value">{value}</div><div class="card-sub">{sub}</div></div>')

    cards = "".join([
        card("기준일", esc(res["기준일"]), f"집계 로트 {t['로트수']}개", "date"),
        card("전체 생산량", f"{f(t['생산량'], '', 2)}<small>톤</small>", f"계획 {f(t['계획량'], '톤', 2)}"),
        card("달성률", f"{f(t['달성률'])}<small>%</small>", f"라인 기준 {first['목표달성률(%)']}% 이상"),
        card("합격률", f"{f(t['합격률'])}<small>%</small>", f"검사 {t['검사수']}건 중 합격 {t['합격수']}건"),
        card("불량률", f"{f(t['불량률'], '', 2)}<small>%</small>", f"불량 {f(t['불량중량'], '톤', 2)}"),
    ])

    def cell(ln, item, text):
        if (ln, item) in breach_lines:
            return f'<td class="num warn">⚠ {text}</td>'
        return f'<td class="num">{text}</td>'

    rows = "".join(
        f"<tr><th>{esc(ln)}</th><td class='num'>{s['로트수']}</td>"
        f"<td class='num'>{f(s['계획량'], '', 2)}</td><td class='num'>{f(s['생산량'], '', 2)}</td>"
        f"{cell(ln, '달성률', f(s['달성률'], '%'))}"
        f"<td class='num'>{s['합격수']} / {s['검사수']}</td>{cell(ln, '합격률', f(s['합격률'], '%'))}"
        f"<td class='num'>{f(s['불량중량'], '', 2)}</td>{cell(ln, '불량률', f(s['불량률'], '%', 2))}"
        f"<td class='num'>{s['비가동']:,}</td></tr>"
        for ln, s in lines.items())
    rows += (f"<tr class='total'><th>전체</th><td class='num'>{t['로트수']}</td>"
             f"<td class='num'>{f(t['계획량'], '', 2)}</td><td class='num'>{f(t['생산량'], '', 2)}</td>"
             f"<td class='num'>{f(t['달성률'], '%')}</td><td class='num'>{t['합격수']} / {t['검사수']}</td>"
             f"<td class='num'>{f(t['합격률'], '%')}</td><td class='num'>{f(t['불량중량'], '', 2)}</td>"
             f"<td class='num'>{f(t['불량률'], '%', 2)}</td><td class='num'>{t['비가동']:,}</td></tr>")

    ach = first["목표달성률(%)"]
    lim = first["불량률관리한계(%)"]
    chart1 = bar_chart("라인별 달성률", [(ln, s["달성률"]) for ln, s in lines.items()],
                       ach, f"{ach}% 이상", lambda v: v < ach)
    chart2 = bar_chart("라인별 불량률", [(ln, s["불량률"]) for ln, s in lines.items()],
                       lim, f"{lim}% 이하", lambda v: v > lim, nd=2)

    breach_html = "".join(
        f"<li><span class='pill warn'>⚠ {esc(b['항목'])}</span><b>{esc(b['대상'])}</b>"
        f"<span>{esc(b['값'])}</span><em>기준 {esc(b['기준'])}</em></li>" for b in breaches
    ) or "<li class='ok'>✔ 이탈 없음</li>"

    check_rows = "".join(
        f"<tr><td><span class='pill alert'>! 데이터 확인 필요</span></td><td class='mono'>{esc(c['로트번호'])}</td>"
        f"<td>{esc(c['라인'])}</td><td class='num'>{cellval(c, '계획량')}</td>"
        f"<td class='num{' strong' if c.get('강조') else ''}'>{cellval(c, '생산량')}</td>"
        f"<td>{esc(c['사유'])}</td></tr>" for c in checks)

    banner = (f'<a class="banner" href="#checks">❗ 데이터 확인 필요 <b>{len(checks)}건</b> — '
              f'합계에서 빼고 아래 목록에 원래 값 그대로 표시했습니다</a>') if checks else ""

    return TEMPLATE.format(
        day=esc(res["기준일"]), banner=banner, cards=cards, rows=rows,
        chart1=chart1, chart2=chart2, breaches=breach_html, n_breach=len(breaches),
        check_rows=check_rows, n_check=len(checks),
        made=datetime.now().strftime("%Y-%m-%d %H:%M"),
    )


TEMPLATE = """<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>생산·품질 하루 현황 {day}</title>
<style>
:root {{
  color-scheme: light;
  --bg: #f4f6fb; --surface: #ffffff; --line: #e3e7ef;
  --text: #191919; --text-2: #5f6673;
  --series: #257de0; --series-hover: #1b64be;
  --critical: #dc3c3d; --critical-bg: #fdecec; --warning: #b77900; --warning-bg: #fff5dc;
  --good: #0a8a1f;
  --hero-1: #1a2a6c; --hero-2: #2a5bd7; --hero-3: #00b894;
}}
@media (prefers-color-scheme: dark) {{
  :root {{
    color-scheme: dark;
    --bg: #111318; --surface: #1b1e25; --line: #2c313b;
    --text: #efefef; --text-2: #a0a6b2;
    --series: #338ced; --series-hover: #6aabf1;
    --critical: #eb6263; --critical-bg: #3a1d1f; --warning: #fbb315; --warning-bg: #3a2f14;
    --good: #0aac23;
  }}
}}
* {{ box-sizing: border-box; }}
body {{ margin: 0; background: var(--bg); color: var(--text);
  font-family: "Pretendard", "Apple SD Gothic Neo", "Malgun Gothic", system-ui, sans-serif; line-height: 1.5; }}
.wrap {{ max-width: 1180px; margin: 0 auto; padding: 0 20px 48px; }}
header {{ background: linear-gradient(120deg, var(--hero-1), var(--hero-2) 55%, var(--hero-3));
  color: #fff; padding: 36px 0 84px; }}
header h1 {{ margin: 0; font-size: 30px; letter-spacing: -0.5px; }}
header p {{ margin: 6px 0 0; opacity: .85; }}
.tag {{ display: inline-block; padding: 3px 10px; border-radius: 99px; background: rgba(255,255,255,.18);
  font-size: 13px; margin-bottom: 10px; backdrop-filter: blur(4px); }}
.cards {{ display: grid; grid-template-columns: repeat(5, 1fr); gap: 14px; margin-top: -60px; }}
.card {{ background: var(--surface); border-radius: 16px; padding: 18px 20px;
  box-shadow: 0 8px 28px rgba(20,30,60,.10); border: 1px solid var(--line); }}
.card-label {{ font-size: 13px; color: var(--text-2); font-weight: 600; }}
.card-value {{ font-size: 32px; font-weight: 800; letter-spacing: -1px; margin-top: 4px;
  font-variant-numeric: tabular-nums; }}
.card-value small {{ font-size: 16px; font-weight: 600; margin-left: 2px; color: var(--text-2); }}
.card-sub {{ font-size: 12.5px; color: var(--text-2); margin-top: 2px; }}
.card.date .card-value {{ font-size: 24px; padding-top: 6px;
  background: linear-gradient(90deg, var(--hero-2), var(--hero-3)); -webkit-background-clip: text;
  background-clip: text; color: transparent; }}
.banner {{ display: block; margin: 18px 0 0; padding: 14px 18px; border-radius: 12px; text-decoration: none;
  background: var(--critical-bg); color: var(--critical); border: 1.5px solid var(--critical); font-weight: 600; }}
.banner:hover {{ filter: brightness(.97); }}
section {{ background: var(--surface); border: 1px solid var(--line); border-radius: 16px;
  padding: 22px 24px; margin-top: 18px; }}
h2 {{ font-size: 18px; margin: 0 0 14px; display: flex; align-items: center; gap: 8px; }}
h2 .count {{ font-size: 13px; font-weight: 700; padding: 2px 9px; border-radius: 99px;
  background: var(--bg); color: var(--text-2); }}
.grid2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 18px; }}
.grid2 section {{ margin-top: 0; }}
table {{ width: 100%; border-collapse: collapse; font-size: 14.5px; }}
th, td {{ padding: 10px 12px; border-bottom: 1px solid var(--line); text-align: left; white-space: nowrap; }}
thead th {{ font-size: 12.5px; color: var(--text-2); font-weight: 600; }}
.num {{ text-align: right; font-variant-numeric: tabular-nums; }}
tr.total th, tr.total td {{ font-weight: 800; border-top: 2px solid var(--text-2); border-bottom: 0; }}
td.warn {{ color: var(--critical); font-weight: 700; }}
.table-scroll {{ overflow-x: auto; }}
.chart {{ width: 100%; height: auto; display: block; }}
.chart .grid {{ stroke: var(--line); stroke-width: 1; }}
.chart .tick {{ fill: var(--text-2); font-size: 11px; }}
.chart .lab {{ fill: var(--text); font-size: 13px; font-weight: 600; }}
.chart .val {{ fill: var(--text); font-size: 13px; font-weight: 700; }}
.chart .bar.bad .val {{ fill: var(--critical); }}
.chart .fill {{ fill: var(--series); transition: fill .15s; }}
.chart .hit {{ fill: transparent; }}
.chart .bar:hover .fill, .chart .bar:focus .fill {{ fill: var(--series-hover); }}
.chart .bar:focus {{ outline: none; }}
.chart .limit {{ stroke: var(--critical); stroke-width: 2; stroke-dasharray: 5 4; }}
.chart .limit-lab {{ fill: var(--critical); font-size: 11.5px; font-weight: 700; }}
.note {{ font-size: 12.5px; color: var(--text-2); margin: 10px 0 0; }}
ul.breach {{ list-style: none; margin: 0; padding: 0; display: grid; gap: 8px; }}
ul.breach li {{ display: flex; flex-wrap: wrap; gap: 10px; align-items: center; padding: 12px 14px;
  border-radius: 10px; background: var(--warning-bg); }}
ul.breach li em {{ color: var(--text-2); font-style: normal; font-size: 13px; margin-left: auto; }}
ul.breach li.ok {{ background: transparent; color: var(--good); font-weight: 700; }}
.pill {{ display: inline-block; font-size: 12px; font-weight: 700; padding: 3px 9px; border-radius: 99px; }}
.pill.warn {{ background: var(--warning); color: #1a1300; }}
.pill.alert {{ background: var(--critical); color: #fff; }}
#checks {{ border: 2px solid var(--critical); }}
#checks h2 {{ color: var(--critical); }}
#checks tbody tr {{ background: var(--critical-bg); }}
.mono {{ font-family: Consolas, "D2Coding", monospace; }}
.na {{ color: var(--text-2); font-style: italic; }}
td.strong {{ font-weight: 800; color: var(--critical); }}
footer {{ margin-top: 22px; font-size: 12.5px; color: var(--text-2); text-align: center; }}
@media (max-width: 900px) {{
  .cards {{ grid-template-columns: repeat(2, 1fr); }}
  .grid2 {{ grid-template-columns: 1fr; }}
}}
@media (forced-colors: active) {{ .chart .fill {{ fill: CanvasText; }} }}
</style>
</head>
<body>
<header><div class="wrap">
  <span class="tag">열연 생산·품질</span>
  <h1>하루 현황 대시보드</h1>
  <p>기준일 {day} · 생산실적 / 품질검사 / 불량이력 / 관리기준</p>
</div></header>
<main class="wrap">
  <div class="cards">{cards}</div>
  {banner}

  <section>
    <h2>라인별 현황</h2>
    <div class="table-scroll"><table>
      <thead><tr><th>라인</th><th class="num">로트</th><th class="num">계획량(톤)</th><th class="num">생산량(톤)</th>
      <th class="num">달성률</th><th class="num">합격/검사</th><th class="num">합격률</th>
      <th class="num">불량중량(톤)</th><th class="num">불량률</th><th class="num">비가동(분)</th></tr></thead>
      <tbody>{rows}</tbody>
    </table></div>
    <p class="note">합격률·불량률은 기준일에 생산한 로트 기준입니다 (검사·불량 기록이 다음 날이어도 포함). '데이터 확인 필요' 행은 합계에서 뺐습니다.</p>
  </section>

  <div class="grid2" style="margin-top:18px">
    <section><h2>라인별 달성률</h2>{chart1}</section>
    <section><h2>라인별 불량률</h2>{chart2}</section>
  </div>

  <section>
    <h2>관리기준 이탈 <span class="count">{n_breach}건</span></h2>
    <ul class="breach">{breaches}</ul>
  </section>

  <section id="checks">
    <h2>❗ 데이터 확인 필요 <span class="count">{n_check}건</span></h2>
    <div class="table-scroll"><table>
      <thead><tr><th>표시</th><th>로트번호</th><th>라인</th><th class="num">계획량(톤)</th>
      <th class="num">생산량(톤) 원래 값</th><th>사유</th></tr></thead>
      <tbody>{check_rows}</tbody>
    </table></div>
    <p class="note">값을 고치지 않고 원본 그대로 보여 줍니다. 원본 담당자 확인 후 다시 생성하세요.</p>
  </section>

  <footer>생성 {made} · python 도구/make_dashboard.py {day}</footer>
</main>
</body>
</html>
"""


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("사용법: python 도구/make_dashboard.py YYYY-MM-DD")
    result = aggregate(sys.argv[1])
    print_summary(result)
    out = ROOT / "docs" / "index.html"
    out.parent.mkdir(exist_ok=True)
    out.write_text(render_html(result), encoding="utf-8")
    print(f"\n✔ 저장: {out}")
