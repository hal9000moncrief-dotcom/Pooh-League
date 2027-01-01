"""2026-27 regular-season isolation and explicit play-date boundaries."""
from collections import Counter
from datetime import datetime, timedelta
import json
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
INPUT_DIR = APP_DIR / "regular-2026-27"
DOCS_DIR = APP_DIR.parent / "docs" / "regular-2026-27"
MANIFEST = INPUT_DIR / "play_dates.json"
EXPECTED_OWNERS = {"Booz", "CDL", "Clay", "Hal", "Mark", "Ron", "Tar"}

def load_play_dates():
    return json.loads(MANIFEST.read_text(encoding="utf-8"))

def resolve_group(day, final=False):
    """Resolve only dates in the league's schedule. Finals use the last day."""
    for pd, group in load_play_dates().items():
        if group["start"] <= day <= group["end"] and (not final or day == group["end"]):
            return int(pd), group
    raise ValueError(f"{day} is not a valid {'Final' if final else 'Normal'} play date")

def dates_through(group, day):
    start = datetime.strptime(group["start"], "%Y%m%d")
    end = datetime.strptime(day, "%Y%m%d")
    while start <= end:
        yield start.strftime("%Y%m%d")
        start += timedelta(days=1)

def lineup_status(draft_map, display_owners):
    counts = Counter(p["owner"] for p in draft_map.values() if p["owner"] != "Undrafted")
    starts = Counter(p["owner"] for p in draft_map.values() if p["started"])
    if set(counts) != set(display_owners) or len(counts) != 7 or any(n != 12 for n in counts.values()):
        raise ValueError(f"Expected seven 12-player rosters; got {dict(counts)}")
    if any(n > 5 for n in starts.values()):
        raise ValueError(f"More than five starters for at least one owner: {dict(starts)}")
    return {owner: starts[owner] == 5 for owner in display_owners}

def matchup(event):
    comp = (event.get("competitions") or [{}])[0]
    teams = {c.get("homeAway"): (c.get("team") or {}).get("abbreviation") for c in comp.get("competitors", [])}
    return (teams.get("away"), teams.get("home"))

def is_complete(event):
    comp = (event.get("competitions") or [{}])[0]
    status = (comp.get("status") or event.get("status") or {}).get("type", {})
    return status.get("state") == "post" and status.get("completed") is True and str(status.get("name", "")).startswith("STATUS_FINAL")

if __name__ == "__main__":
    import sys
    mode=sys.argv[2] if len(sys.argv)>2 else "normal"
    try:
        pd, group=resolve_group(sys.argv[1], final=mode=="final")
    except ValueError as e:
        print(e, file=sys.stderr)
        sys.exit(1)
    print(f"PD{pd}")
