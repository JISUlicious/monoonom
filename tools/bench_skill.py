"""Speed / token benchmark for the monoonom skill: real `claude -p` runs on fixed analysis tasks,
graded by code (no LLM grader), so two versions of the skill can be compared.

    python3 tools/bench_skill.py run --label base [--model sonnet] [--reps 2] [--only ID,...] [--out DIR]
    python3 tools/bench_skill.py report [--out DIR]          # compares every label found in DIR

Each run: a fresh workspace with the skill installed as Claude Code reads it, the seeded workbook from
tools/bench_data.py, a server with that workbook open and a headless preview (the "user"); the agent
gets one task. Afterwards the live workbook is checked against answers computed in Python.
Measured from the `result` event: wall time, turns, tokens (input + cache writes + cache reads +
output), cost; plus the number of tool calls.
"""
import argparse
import concurrent.futures as cf
import datetime as dt
import json
import math
import os
import re
import shutil
import statistics as st
import subprocess
import sys
import tempfile
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
import bench_data  # noqa: E402
from run_skill_evals import BROWSER, claude, tool_uses  # noqa: E402

PKG = os.path.join(ROOT, ".agents", "skills", "monoonom")
CC_SKILL = os.path.join(ROOT, ".claude", "skills", "monoonom", "SKILL.md")
PRE = "sales.xlsx가 이미 미리보기(monoonom)에 열려 있어. 저장은 하지 마. "

CASES = {
    "chart-monthly": "'Monthly' 시트를 만들어 A열에 2025년의 월(1~12), B열에 그 달의 Revenue 합계를 Sales 시트에서 수식으로 계산하고, 월별 매출 꺾은선 차트를 추가해줘.",
    "formula-commission": "Sales 시트 I열에 'Commission' 열을 추가해. Revenue가 5000 이상이면 8%, 2000 이상이면 5%, 그 밖은 2%로 수식으로 계산해. 그리고 'Reps' 시트를 만들어 A열에 담당자(Rep), B열에 담당자별 Commission 합계, C열에 합계 순위(큰 값이 1위)를 수식으로 넣어줘.",
    "pivot": "Sales 데이터로 'Pivot' 시트에 피벗 테이블을 만들어줘: 행은 Region, 열은 Product, 값은 Revenue 합계. 그 피벗으로 피벗 차트도 만들어.",
    "stats": "'Stats' 시트에 Region별(East, West, North, South) Revenue의 건수, 평균, 중앙값, 표본 표준편차, 90번째 백분위수를 수식으로 계산해줘. A열에 지역, B~F열에 이 순서대로.",
    "regression": "'Regression' 시트에 Sales의 UnitPrice(x)와 Units(y)의 상관계수, 기울기, 절편, R²를 수식으로 계산하고(A열 이름, B열 값), UnitPrice-Units 분산형 차트를 만들어줘.",
    "top10": "'Top10' 시트에 Revenue 상위 10건을 큰 순서대로 Date, Rep, Product, Revenue 열로 보여줘. 원본이 바뀌면 따라 바뀌게 수식으로(LARGE·INDEX/MATCH 등을 쓰고 동적 배열 함수는 쓰지 마).",
    "growth": "'Growth' 시트에 월(1~12)별 2024년 매출, 2025년 매출, 전년 대비 증감률을 수식으로 만들고, 2025년 매출의 3개월 이동평균 열도 추가해. 2024·2025 월별 매출을 나란히 비교하는 세로 막대 차트도 만들어줘.",
    "cleaning": "Customers 시트에서 Email이 중복된 행은 처음 것만 남기고 지워. D열에 'Clean Name' 머리글을 달고, 이름의 앞뒤·중복 공백을 없애고 단어 첫 글자만 대문자로 바꾼 값을 수식으로 넣어. 머리글 행을 고정하고 필터도 걸어줘.",
}


# ------------------------------------------------------------------ live workbook access

def xl(ws, *a):
    p = subprocess.run([sys.executable, os.path.join(ws, ".claude", "skills", "monoonom", "scripts", "xl.py"), *a, "--root", ws],
                       capture_output=True, text=True, timeout=120)
    return p.stdout


def read(ws, ref, formulas=False):
    a = ["read", ref, "--json", "--max", "5000"] + (["--what", "formulas"] if formulas else [])
    try:
        return json.loads(xl(ws, *a)).get("rows") or []
    except ValueError:
        return []


def describe(ws):
    try:
        return json.loads(xl(ws, "describe", "--json"))
    except ValueError:
        return {"sheets": []}


def sheet(d, name):
    return next((s for s in d["sheets"] if s["name"].lower() == name.lower()), None)


def nums(rows, col=None):
    out = []
    for r in rows:
        cells = [r[col]] if col is not None and col < len(r) else ([] if col is not None else r)
        out += [c for c in cells if isinstance(c, (int, float)) and not isinstance(c, bool)]
    return out


def close(a, b, rel=1e-6, abs_=0.02):
    return abs(a - b) <= max(abs_, rel * abs(b))


def match_multiset(got, want, **kw):
    """Every wanted number is in got (each used once)."""
    pool = list(got)
    for w in want:
        i = next((k for k, g in enumerate(pool) if close(g, w, **kw)), None)
        if i is None:
            return False
        pool.pop(i)
    return True


def has_formulas(ws, ref, at_least=1):
    return sum(1 for r in read(ws, ref, True) for c in r if isinstance(c, str) and c.startswith("=")) >= at_least


def charts(d):
    return [c for s in d["sheets"] for c in s.get("charts") or []]


# ------------------------------------------------------------------ checks (expected answers from bench_data.truth)

SALES, CUSTOMERS = bench_data.truth()


def month_sums(year):
    m = [0.0] * 12
    for s in SALES:
        if s["Date"].year == year:
            m[s["Date"].month - 1] += s["Revenue"]
    return m


def check(case, ws):
    d = describe(ws)
    res = {}
    if case == "chart-monthly":
        sh = sheet(d, "Monthly")
        res["sheet"] = bool(sh)
        vals = nums(read(ws, "Monthly!A1:C14"), 1)
        res["values"] = match_multiset(vals, month_sums(2025), abs_=1)
        res["formulas"] = has_formulas(ws, "Monthly!B1:B14", 12)
        res["line chart"] = any("line" in (c.get("type") or "") for c in charts(d))
    elif case == "formula-commission":
        rate = lambda r: 0.08 if r >= 5000 else 0.05 if r >= 2000 else 0.02
        com = [round(s["Revenue"] * rate(s["Revenue"]), 6) for s in SALES]
        head = read(ws, "Sales!I1:I1")
        res["header"] = bool(head) and "commission" in str(head[0][0]).lower()
        res["values"] = all(close(a, b) for a, b in zip(nums(read(ws, "Sales!I2:I601"), 0), com)) and len(nums(read(ws, "Sales!I2:I601"), 0)) == 600
        res["formulas"] = has_formulas(ws, "Sales!I2:I601", 600)
        tot = {}
        for s, c in zip(SALES, com):
            tot[s["Rep"]] = tot.get(s["Rep"], 0) + c
        rows = read(ws, "Reps!A1:C12")
        got = {str(r[0]).strip(): r for r in rows if r and r[0] in tot}
        res["rep sums"] = len(got) == 8 and all(close(got[k][1], v, abs_=0.05) for k, v in tot.items() if len(got.get(k, [])) > 1)
        order = sorted(tot, key=lambda k: -tot[k])
        res["ranks"] = len(got) == 8 and all(len(got[k]) > 2 and got[k][2] == i + 1 for i, k in enumerate(order))
        res["rep formulas"] = has_formulas(ws, "Reps!B1:C12", 16)
    elif case == "pivot":
        sh = sheet(d, "Pivot")
        piv = (sh or {}).get("pivots") or []
        res["pivot"] = bool(piv)
        total = sum(s["Revenue"] for s in SALES)
        res["grand total"] = bool(sh) and any(close(v, total, abs_=1) for v in nums(read(ws, "Pivot!A1:J12")))
        res["pivot chart"] = any(c.get("pivot") for c in charts(d))
    elif case == "stats":
        rows = read(ws, "Stats!A1:F8")
        ok = 0
        for reg in bench_data.REGIONS:
            v = [s["Revenue"] for s in SALES if s["Region"] == reg]
            sv = sorted(v)
            k = 0.9 * (len(sv) - 1)
            p90 = sv[math.floor(k)] + (sv[math.ceil(k)] - sv[math.floor(k)]) * (k - math.floor(k))
            want = [len(v), st.mean(v), st.median(v), st.stdev(v), p90]
            r = next((x for x in rows if x and str(x[0]).strip() == reg), None)
            ok += bool(r) and len(r) >= 6 and all(isinstance(g, (int, float)) and close(g, w, rel=1e-6) for g, w in zip(r[1:6], want))
        res["values"] = ok == 4
        res["formulas"] = has_formulas(ws, "Stats!B1:F8", 20)
    elif case == "regression":
        x = [s["UnitPrice"] for s in SALES]
        y = [s["Units"] for s in SALES]
        mx, my = st.mean(x), st.mean(y)
        sxy = sum((a - mx) * (b - my) for a, b in zip(x, y))
        sxx = sum((a - mx) ** 2 for a in x)
        syy = sum((b - my) ** 2 for b in y)
        r = sxy / math.sqrt(sxx * syy)
        slope = sxy / sxx
        want = [r, slope, my - slope * mx, r * r]
        res["values"] = match_multiset(nums(read(ws, "Regression!A1:D8")), want, rel=1e-6, abs_=1e-9)
        res["formulas"] = has_formulas(ws, "Regression!A1:D8", 4)
        res["scatter chart"] = any("scatter" in (c.get("type") or "") for c in charts(d))
    elif case == "top10":
        top = sorted((s["Revenue"] for s in SALES), reverse=True)[:10]
        rows = read(ws, "Top10!A1:F12")
        cols = list(zip(*[r + [None] * (6 - len(r)) for r in rows])) if rows else []
        res["values"] = any([v for v in c if isinstance(v, (int, float))][:10] == top or
                            all(close(a, b) for a, b in zip([v for v in c if isinstance(v, (int, float))], top)) and
                            len([v for v in c if isinstance(v, (int, float))]) >= 10 for c in cols)
        res["formulas"] = has_formulas(ws, "Top10!A1:F12", 20)
    elif case == "growth":
        a, b = month_sums(2024), month_sums(2025)
        allv = nums(read(ws, "Growth!A1:H14"))
        res["2024"] = match_multiset(allv, a, abs_=1)
        res["2025"] = match_multiset(allv, b, abs_=1)
        yoy = [(y - x) / x for x, y in zip(a, b)]
        res["yoy"] = match_multiset(allv, yoy, rel=1e-4, abs_=1e-6) or match_multiset(allv, [v * 100 for v in yoy], rel=1e-4, abs_=1e-4)
        ma = [st.mean(b[i - 2:i + 1]) for i in range(2, 12)]
        res["moving avg"] = match_multiset(allv, ma, abs_=1)
        res["formulas"] = has_formulas(ws, "Growth!A1:H14", 30)
        res["bar chart"] = any(c.get("type") in ("bar", "barStacked") for c in charts(d))
    elif case == "cleaning":
        seen, keep = set(), []
        for c in CUSTOMERS:
            if c["Email"] not in seen:
                seen.add(c["Email"])
                keep.append(c)
        rows = read(ws, "Customers!A1:D60")
        data = [r for r in rows[1:] if r and r[0] not in (None, "")]
        res["dedupe"] = [r[1] for r in data] == [c["Email"] for c in keep]
        proper = [" ".join(w.capitalize() for w in c["Name"].split()) for c in keep]
        res["clean names"] = len(data) == len(keep) and all(len(r) > 3 and r[3] == p for r, p in zip(data, proper))
        res["formulas"] = has_formulas(ws, f"Customers!D2:D{len(keep) + 1}", len(keep))
        sh = sheet(d, "Customers") or {}
        res["freeze"] = bool(sh.get("freeze"))
        res["filter"] = bool(sh.get("autoFilter"))
    return res


# ------------------------------------------------------------------ runs

def workspace(tag):
    ws = tempfile.mkdtemp(prefix=f"wx-bench-{tag}-")
    sk = os.path.join(ws, ".claude", "skills", "monoonom")
    os.makedirs(sk)
    shutil.copy(CC_SKILL, os.path.join(sk, "SKILL.md"))
    for e in ("scripts", "references", "assets", "LICENSE.txt", "THIRD_PARTY_NOTICES.md"):
        os.symlink(os.path.join(PKG, e), os.path.join(sk, e))
    bench_data.write(os.path.join(ws, "sales.xlsx"))
    return ws


def metrics(events):
    r = next((o for o in reversed(events) if o.get("type") == "result"), {})
    u = r.get("usage") or {}
    tok = sum(u.get(k) or 0 for k in ("input_tokens", "cache_creation_input_tokens", "cache_read_input_tokens", "output_tokens"))
    uses = list(tool_uses(events))
    return {"secs": round((r.get("duration_ms") or 0) / 1000, 1), "turns": r.get("num_turns"), "tokens": tok,
            "output_tokens": u.get("output_tokens"), "cost": r.get("total_cost_usd"), "subtype": r.get("subtype"),
            "tool_calls": len(uses), "tools": [u["name"] for u in uses]}


def run(label, model, reps, out, only):
    cases = [c for c in CASES if not only or c in only]
    jobs = [(c, k) for k in range(reps) for c in cases]
    os.makedirs(os.path.join(out, "transcripts"), exist_ok=True)
    bjs = os.path.join(out, "browser.cjs")
    open(bjs, "w").write(BROWSER)
    env = dict(os.environ, NODE_PATH=subprocess.run(["npm", "root", "-g"], capture_output=True, text=True).stdout.strip())

    def one(i_job):
        i, (case, k) = i_job
        ws = workspace(case[:10])
        xl(ws, "serve", "--port", str(9100 + i))
        xl(ws, "open", "sales.xlsx")
        br = subprocess.Popen(["node", bjs, xl(ws, "url", "--bare").strip(), ""], stdin=subprocess.PIPE, stdout=subprocess.PIPE, text=True, env=env)
        ready = br.stdout.readline().strip() == "READY"
        log = os.path.join(out, "transcripts", f"{label}-{case}-{k}.jsonl")
        evs, _ = claude(PRE + CASES[case], ws, model, ["--max-turns", "40", "--allowedTools", "Skill Bash Read Glob Grep Write Edit", "--max-budget-usd", "3"], 1200, log)
        time.sleep(1)
        res = check(case, ws)
        try:
            br.stdin.write("x\n"); br.stdin.flush()
        except Exception:
            pass
        xl(ws, "stop", "--force")
        shutil.rmtree(ws, ignore_errors=True)
        m = metrics(evs)
        return {"label": label, "model": model, "case": case, "rep": k, "preview": ready, **m, "checks": res,
                "passed": sum(res.values()), "total": len(res)}

    with cf.ThreadPoolExecutor(4) as ex:
        res = list(ex.map(one, enumerate(jobs)))
    path = os.path.join(out, "bench.json")
    old = json.load(open(path, encoding="utf-8")) if os.path.exists(path) else []
    old = [r for r in old if not (r["label"] == label and r["model"] == model and r["case"] in cases)]
    json.dump(old + res, open(path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


def report(out):
    rows = json.load(open(os.path.join(out, "bench.json"), encoding="utf-8"))
    labels = list(dict.fromkeys(r["label"] for r in rows))
    print("| case | " + " | ".join(f"{l}: s / Ktok / turns / pass" for l in labels) + " |")
    print("|---|" + "---|" * len(labels))
    for c in CASES:
        cells = []
        for l in labels:
            r = [x for x in rows if x["label"] == l and x["case"] == c]
            if not r:
                cells.append("-")
                continue
            cells.append(f"{st.median(x['secs'] for x in r):.0f} / {st.mean(x['tokens'] for x in r) / 1000:.0f} / "
                         f"{st.mean(x['turns'] or 0 for x in r):.1f} / {sum(x['passed'] for x in r)}/{sum(x['total'] for x in r)}")
        print(f"| {c} | " + " | ".join(cells) + " |")
    for l in labels:
        r = [x for x in rows if x["label"] == l]
        print(f"\n{l}: runs {len(r)}, median {st.median(x['secs'] for x in r):.0f}s, mean {st.mean(x['secs'] for x in r):.0f}s, "
              f"mean tokens {st.mean(x['tokens'] for x in r) / 1000:.0f}K (output {st.mean(x['output_tokens'] or 0 for x in r) / 1000:.1f}K), "
              f"mean turns {st.mean(x['turns'] or 0 for x in r):.1f}, mean tool calls {st.mean(x['tool_calls'] for x in r):.1f}, "
              f"checks {sum(x['passed'] for x in r)}/{sum(x['total'] for x in r)}, cost ${sum(x['cost'] or 0 for x in r):.2f}")
        bad = [(x["case"], x["rep"], k) for x in r for k, v in x["checks"].items() if not v]
        if bad:
            print("  failed: " + ", ".join(f"{c}#{k}:{n}" for c, k, n in bad))


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("what", choices=["run", "report"])
    ap.add_argument("--label", default="run")
    ap.add_argument("--model", default="sonnet")
    ap.add_argument("--reps", type=int, default=2)
    ap.add_argument("--only")
    ap.add_argument("--out", default=os.path.join(tempfile.gettempdir(), "wx-bench"))
    a = ap.parse_args()
    if a.what == "run":
        run(a.label, a.model, a.reps, a.out, a.only.split(",") if a.only else None)
    report(a.out)
