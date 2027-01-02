#!/usr/bin/env bash
# Jan 2, 2027 only: run the normal scorer every eight minutes during PD1.
# The usual schedule remains enabled; never overwrite intervening main changes.
set -euo pipefail
export TZ=America/Chicago RUN_MODE=normal
docs=docs/regular-2026-27
players="$docs/today_players.html"
owners="$docs/today_owners.html"
xlsx="$docs/Today_PoohPoints_SEC_ByOwner_2027-01-02.xlsx"
if [[ ${1:-} == --dry-run ]]; then
    # Only use in a disposable test checkout. No git writes or pushes.
    dry_run=yes
    end=2359
else
    dry_run=no
    [[ ${GITHUB_ACTIONS:-} == true ]] || { echo "Run only on a disposable GitHub Actions runner"; exit 1; }
    end=${1:?Central end time HHMM required}
    [[ "$end" =~ ^[0-9]{4}$ ]] || exit 1
    git config user.name pooh-bot
    git config user.email pooh-bot@users.noreply.github.com
fi
refresh() {
    local start
    if [[ "$dry_run" == no ]]; then
        git fetch origin main || return 1
        git checkout --detach -f origin/main || return 1
        if [[ -f "$docs/Final_Owners_PD1.html" ]]; then
            echo "PD1 has been finalized; stopping."
            exit 0
        fi
    fi
    start=$(date -Iseconds)
    echo "PD1 Normal refresh: $start"
    local logfile
    logfile=$(mktemp)
    if ! timeout 150s python -u app/python_today_pooh.py 20270102 | tee "$logfile"; then
        rm -f "$logfile"
        return 1
    fi
    if ! grep -Fxq 'SEC events after strict date filter: 8' "$logfile"; then
        echo "Incomplete scoreboard. Keep the previously published stats."
        rm -f "$logfile"
        return 1
    fi
    rm -f "$logfile"
    # If ESPN temporarily omits a previously captured game/team, don't regress.
    python - "$players" "$owners" "$xlsx" <<'PY'
import subprocess, sys, zipfile
from pathlib import Path
from bs4 import BeautifulSoup
players, owners, xlsx = sys.argv[1:]
def pairs(html):
    result = set()
    for row in BeautifulSoup(html, "html.parser").select("tbody tr"):
        cols = [c.get_text(strip=True) for c in row.select("td")]
        if len(cols) >= 6:
            result.add((cols[4], cols[5]))  # team, game
    return result
old = subprocess.check_output(["git", "show", f"HEAD:{players}"]).decode()
new = Path(players).read_text()
assert "2026–27 PD1" in new and "2026–27 PD1" in Path(owners).read_text()
assert pairs(old) <= pairs(new), "Previously captured game/team missing; preserve published data"
assert len(BeautifulSoup(Path(owners).read_text(), "html.parser").select("tbody tr")) == 7
with zipfile.ZipFile(xlsx) as z:
    assert z.testzip() is None
print("Verified PD1 output, seven owners, and no missing prior game/team.")
PY
    local validation=$?
    [[ $validation == 0 ]] || return 1
    if [[ "$dry_run" == yes ]]; then return 0; fi
    if git diff --quiet -- "$players" "$owners"; then
        echo "Scores unchanged; no deployment required."
        return 0
    fi
    git add -- "$players" "$owners" "$xlsx" || return 1
    git commit -m "Pooh 2026-27: PD1 live refresh $(date +%H:%M) CT" || return 1
    # No rebase or force-push: after a conflict, repeat from the new main.
    git push origin HEAD:main || return 1
    echo "Published score revision $(git rev-parse HEAD)"
}
if [[ "$dry_run" == yes ]]; then refresh; exit; fi
while [[ $(date +%Y%m%d) == 20270102 && $(date +%H%M) < "$end" ]]; do
    start_epoch=$(date +%s)
    if refresh; then
        # First pregame check now, then wait until 11:50 CT.
        if [[ $(date +%H%M) < 1150 ]]; then
            sleep "$(( $(date -d '2027-01-02 11:50' +%s) - $(date +%s) ))"
        else
            elapsed=$(( $(date +%s) - start_epoch ))
            delay=$(( 480 - elapsed ))
            sleep "$((delay > 0 ? delay : 1))"
        fi
    else
        echo "::warning::Refresh failed; keeping existing publication and retrying in 60 seconds."
        sleep 60
    fi
done
