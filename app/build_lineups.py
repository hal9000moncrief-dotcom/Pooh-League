"""Maintain confirmed lineups by play date and render public lineup pages.
Never infer starters from draft order or a previous play date.
"""
import argparse
from collections import Counter
from html import escape
import json
from pathlib import Path
from openpyxl import load_workbook
from season import INPUT_DIR, DOCS_DIR, load_play_dates, EXPECTED_OWNERS

def workbook_path(pd, inputs=INPUT_DIR):
    return inputs / "SubmittedLineups" / f"PD{pd}.xlsx"

def selected(ws):
    owners = {}
    for name, owner, started in list(ws.values)[1:]:
        if owner in EXPECTED_OWNERS:
            owners.setdefault(owner, [])
            if str(started).strip().lower() in {"yes", "y", "true", "1"}:
                owners[owner].append(name)
    if set(owners) != EXPECTED_OWNERS:
        raise ValueError("Draft board is missing an expected owner")
    return owners

def position(value):
    value = str(value or "").strip().upper()
    return {"G":"G", "GUARD":"G", "F":"F", "FORWARD":"F", "C":"F", "CENTER":"F", "CENTRE":"F"}.get(value)

def audit(names, roster, schools):
    errors = []
    count = Counter()
    for name in names:
        school, pos = roster[name]
        if school not in schools:
            errors.append(f"{name} ({school}) has an open date")
        normalized = position(pos)
        if normalized is None:
            errors.append(f"{name} has an unrecognized position ({pos})")
        else:
            count[normalized] += 1
    if len(names) == 5 and (count["G"] < 2 or count["F"] < 2):
        errors.append(f"Only {count['G']} guards and {count['F']} forwards (minimum 2 each; centers count as forwards)")
    return errors

def read_roster(inputs=INPUT_DIR):
    ws = load_workbook(inputs / "rosters.xlsx", data_only=True).active
    rows = list(ws.values)
    header = {v:i for i,v in enumerate(rows[0])}
    return {r[header["Name"]]:(r[header["Team"]],r[header["Position"]]) for r in rows[1:] if r[header["Name"]]}

def load_names(docs=DOCS_DIR):
    ws = load_workbook(docs / "Team_Names.xlsx", data_only=True).active
    return {r[0]:r[1] for r in list(ws.values)[1:] if r[0] and r[1]}

def submit(pd, owner, names, inputs=INPUT_DIR):
    if owner not in EXPECTED_OWNERS:
        raise ValueError("Unknown owner")
    if len(names) != 5 or len(set(names)) != 5:
        raise ValueError("A submission must specify five distinct players")
    if (inputs/"Lineups"/f"PD{pd}.xlsx").exists():
        raise ValueError("Play date is finalized; do not replace it automatically")
    target = workbook_path(pd, inputs)
    wb = load_workbook(target if target.exists() else inputs/"ByCoach.xlsx")
    ws = wb.active
    owned = {r[0].value for r in ws.iter_rows(min_row=2) if r[1].value == owner}
    if not set(names) <= owned:
        raise ValueError(f"Players not on {owner}'s roster: {sorted(set(names)-owned)}")
    if not target.exists():
        for row in ws.iter_rows(min_row=2):
            row[2].value = None
    if set(selected(ws)[owner]) == set(names) and target.exists():
        return False
    for name, raw_owner, started in ws.iter_rows(min_row=2):
        if raw_owner.value == owner:
            started.value = "Yes" if name.value in names else "No"
    target.parent.mkdir(parents=True, exist_ok=True)
    wb.save(target)
    return True

def render(pd, groups, inputs=INPUT_DIR, docs=DOCS_DIR):
    path = workbook_path(pd, inputs)
    archive = inputs/"Lineups"/f"PD{pd}.xlsx"
    ws = load_workbook(archive if archive.exists() else path, data_only=True).active
    owners = selected(ws)
    names = load_names(docs)
    roster = read_roster(inputs)
    schools = {team for matchup in groups[str(pd)]["games"] for team in matchup}
    issues = {}
    rows = []
    for owner, players in owners.items():
        if len(players) == 5:
            issues[owner] = audit(players, roster, schools)
            for i, player in enumerate(players):
                school, pos = roster[player]
                title = f"<td rowspan='5'>{escape(names[owner])}</td>" if i == 0 else ""
                rows.append(f"<tr>{title}<td>{escape(player)}</td><td>{escape(str(school))}</td><td>{escape(str(pos))}</td></tr>")
        else:
            rows.append(f"<tr><td>{escape(names[owner])}</td><td colspan='3' class='pending'>Pending lineup</td></tr>")
    received = sum(len(p) == 5 for p in owners.values())
    start,end = (groups[str(pd)][k] for k in ("start","end"))
    fmt=lambda x:f"{x[:4]}-{x[4:6]}-{x[6:]}"
    date=fmt(start) + (f" to {fmt(end)}" if end!=start else "")
    dates=sorted(int(p.stem[2:]) for p in (inputs/"SubmittedLineups").glob("PD*.xlsx"))
    links=" | ".join(f"<a href='Lineups_PD{d}.html'>PD{d}</a>" for d in dates)
    html=f"""<!doctype html><html lang='en'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width, initial-scale=1'><title>Pooh League Lineups — PD{pd}</title>
<style>body{{font-family:Arial,sans-serif;margin:16px;background:white}}main{{max-width:900px;margin:auto;border:3px solid black;background:#ffffcc;padding:12px}}h1{{background:#c0c0c0;text-align:center;padding:10px}}table{{width:100%;border-collapse:collapse;background:white}}th,td{{border:1px solid black;padding:8px;text-align:left}}th{{background:#66ccff}}td.pending{{color:#555;font-style:italic}}a{{color:#000;font-weight:bold}}.count{{font-weight:bold}}</style></head><body><main><h1>Pooh League — PD{pd} Lineups</h1><p>{date} · <span class='count'>{received} of 7 lineups submitted</span></p><p><a href='./'>Regular season home</a> | {links}</p>
<table><thead><tr><th>Owner</th><th>Player</th><th>School</th><th>Position</th></tr></thead><tbody>{''.join(rows)}</tbody></table><p>Lineups appear as submitted. Centers count as forwards.</p></main></body></html>"""
    (docs/f"Lineups_PD{pd}.html").write_text(html,encoding="utf-8")
    # A correction to an older PD must not move the current page backwards.
    if pd == max(dates):
        (docs/"current_lineups.html").write_text(html,encoding="utf-8")
    else:
        # Recreate latest page to update its navigation.
        render(max(dates),groups,inputs,docs)
    return {"pd":pd,"received":received,"issues":{k:v for k,v in issues.items() if v},"pending":[o for o,p in owners.items() if len(p)!=5]}

def main():
    p=argparse.ArgumentParser()
    p.add_argument("--pd",type=int,required=True)
    p.add_argument("--owner")
    p.add_argument("--players",nargs=5)
    args=p.parse_args()
    groups=load_play_dates()
    if str(args.pd) not in groups:
        p.error("Unknown play date")
    if bool(args.owner)!=bool(args.players):
        p.error("Use --owner and --players together")
    if args.owner:
        submit(args.pd,args.owner,args.players)
    print(json.dumps(render(args.pd,groups),ensure_ascii=False))
if __name__=="__main__":
    main()
