"""Season rollover regression tests; simulated scores never leave a temporary directory."""
import contextlib
import io
import os
import shutil
import sys
import tempfile
import unittest
from collections import Counter
from pathlib import Path
from unittest.mock import patch

from bs4 import BeautifulSoup
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))
import season
import resolve_pd
import python_today_pooh as scorer
import build_summary_to_date as standings
import build_player_pooh_summary as player_summary
import build_team_pages as teams
import build_stat_pages as stats

class RolloverTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        self.root=Path(self.temp.name)
        self.inputs=self.root/"inputs"; self.inputs.mkdir()
        self.docs=self.root/"docs"; self.docs.mkdir()
        self.draft=self.inputs/"SubmittedLineups"/"PD1.xlsx"; self.draft.parent.mkdir()
        shutil.copy2(season.INPUT_DIR/"ByCoach.xlsx",self.draft)
        # Simulate two missing lineups independently of current production inputs.
        wb=load_workbook(self.draft)
        for row in wb.active.iter_rows(min_row=2):
            if row[1].value in {"Hal","CDL"}: row[2].value=None
        wb.save(self.draft)
        self.team_names=self.docs/"Team_Names.xlsx"
        shutil.copy2(season.DOCS_DIR/"Team_Names.xlsx",self.team_names)
        self.rosters=season.INPUT_DIR/"rosters.xlsx"
        self.events=[]
        self.boxes={}
        rows=list(load_workbook(self.rosters,data_only=True).active.values)[1:]
        by_school={}
        for r in rows:
            if r[3]=="Undrafted": continue
            by_school.setdefault(r[4],[]).append(r[0])
        _,group=season.resolve_group("20270102",True)
        for n,(away,home) in enumerate(group["games"],1):
            players=[]
            for school in (away,home):
                for name in by_school.get(school,[]):
                    players.append(dict(team=school,player=name,pooh=11,pts=10,reb=3,ast=2,stl=1,blk=0,to=1,pf=2,min=20.0,fgm=4,fga=7,**{"3pm":1,"3pa":2},ftm=1,fta=2))
            event={"id":str(n),"competitions":[{"competitors":[
                {"homeAway":side,"team":{"abbreviation":school},"score":str(sum(p["pts"] for p in players if p["team"]==school))}
                for side,school in (("away",away),("home",home))],
                "status":{"type":{"state":"post","completed":True,"name":"STATUS_FINAL","detail":"Final"}}}]}
            self.events.append(event); self.boxes[str(n)]=players

    def tearDown(self):
        self.temp.cleanup()

    def fake_complete_lineups(self):
        # Only in fixture. Do not infer Hal's or CDL's real lineup.
        wb=load_workbook(self.draft);ws=wb.active
        counts=Counter()
        for name,owner,started in list(ws.iter_rows(min_row=2)):
            if owner.value in {"Hal","CDL"}:
                counts[owner.value]+=1
                started.value="Yes" if counts[owner.value]<=5 else "No"
        wb.save(self.draft)

    def run_score(self,mode):
        with patch.multiple(scorer,INPUT_DIR=self.inputs,DOCS_DIR=self.docs,DRAFT_XLSX=self.draft,TEAM_NAMES_XLSX=self.team_names,
                            get_sec_events=lambda day:self.events,get_boxscore_players=lambda event:self.boxes[event]), \
             patch.object(sys,"argv",["python_today_pooh.py","20270102"]),patch.dict(os.environ,{"RUN_MODE":mode}),contextlib.redirect_stdout(io.StringIO()):
            scorer.main()

    def test_tbd_tipoff_day(self):
        self.assertEqual(scorer.event_local_yyyymmdd({"date":"2027-01-30T05:00Z","timeValid":False}),"20270130")
        self.assertEqual(scorer.event_local_yyyymmdd({"date":"2027-01-30T05:00Z","timeValid":True}),"20270129")

    def test_schedule(self):
        groups=season.load_play_dates()
        self.assertEqual(len(groups),19)
        self.assertEqual(sum(len(g["games"]) for g in groups.values()),144)
        for pd,g in groups.items():
            self.assertEqual(resolve_pd.resolve_pd(str(season.INPUT_DIR/"PD.xlsx"),g["end"]),f"PD{pd}")
        self.assertEqual(season.resolve_group("20270105")[0],2)
        self.assertEqual(list(season.dates_through(groups["2"],"20270105")),["20270105"])
        with self.assertRaises(ValueError):season.resolve_group("20270105",True)
        with self.assertRaises(ValueError):season.resolve_group("20270103")

    def test_missing_lineup_blocks_final_and_live_is_pending(self):
        board,owners=scorer.load_draft_board(self.draft,scorer.load_team_name_map(self.team_names))
        self.assertEqual(len(board),84)
        self.assertEqual(len(owners),7)
        self.assertEqual(sum(x["started"] for x in board.values()),25)
        with self.assertRaisesRegex(SystemExit,"missing or incomplete lineups"):self.run_score("final")
        self.assertFalse((self.docs/"today_owners.html").exists())
        self.run_score("normal")
        html=(self.docs/"today_owners.html").read_text()
        self.assertEqual(html.count("Pending lineup"),2)
        self.assertIn("Three Dawg Nite",html)
        self.assertIn("The Backslashers",html)

    def test_unfinished_or_incomplete_games_block_final(self):
        self.fake_complete_lineups()
        s=self.events[0]["competitions"][0]["status"]["type"]
        s.update(state="in",completed=False,name="STATUS_IN_PROGRESS")
        with self.assertRaisesRegex(SystemExit,"not final"):self.run_score("final")
        s.update(state="post",completed=True,name="STATUS_FINAL")
        game=self.events.pop()
        with self.assertRaisesRegex(SystemExit,"missing expected games"):self.run_score("final")
        self.events.append(game)
        self.events[0]["competitions"][0]["competitors"][0]["score"]="999"
        with self.assertRaisesRegex(SystemExit,"do not reconcile"):self.run_score("final")
        self.assertFalse((self.docs/"today_owners.html").exists())
        self.assertFalse((self.inputs/"Lineups").exists())

    def test_successful_final_and_summary_pipeline(self):
        self.fake_complete_lineups()
        self.run_score("final")
        owner_html=self.docs/"today_owners.html"
        self.assertEqual(BeautifulSoup(owner_html.read_text(),"html.parser").select("tbody tr")[0].select("td")[1].text,"55")
        for tr in BeautifulSoup(owner_html.read_text(),"html.parser").select("tbody tr"):
            self.assertEqual([td.text for td in tr.select("td")][1:],["55","5"])
        self.assertTrue((self.inputs/"Lineups/PD1.xlsx").exists())
        shutil.copy2(owner_html,self.docs/"Final_Owners_PD1.html")
        shutil.copy2(self.docs/"today_players.html",self.docs/"Final_Players_PD1.html")
        with contextlib.redirect_stdout(io.StringIO()),patch.object(sys,"argv",["build"]):
            with patch.multiple(standings,DOCS_DIR=self.docs,TEAM_NAMES_XLSX=self.team_names):standings.main()
            with patch.multiple(player_summary,DOCS_DIR=self.docs,TEAM_NAMES_XLSX=self.team_names,ROSTERS_XLSX=self.rosters,OUT_PLAYER=self.docs/"Player_Pooh_Summary.html",OUT_BY_TEAM=self.docs/"Pooh_Summary_By_Team.html"):player_summary.main()
            with patch.multiple(teams,DOCS_DIR=self.docs,TEAM_NAMES_XLSX=self.team_names,ROSTERS_XLSX=self.rosters,OUT_DIR=self.docs/"Teams"):teams.main()
            with patch.multiple(stats,DOCS_DIR=self.docs,TEAM_NAMES_XLSX=self.team_names,ROSTERS_XLSX=self.rosters):
                with patch.object(stats,"get_sec_events",side_effect=AssertionError("should not refetch ESPN")):stats.main()
        self.assertEqual(len(list((self.docs/"Teams").glob("*.html"))),8)
        self.assertIn("55", (self.docs/"SummaryToDate.html").read_text())
        self.assertIn("57.1%",(self.docs/"FieldGoalPercentage.html").read_text())
        self.assertIn("Rueben Chinyelu",(self.docs/"Player_Pooh_Summary.html").read_text())
        # Changing the active lineup after finalization must not change archived PD1.
        wb=load_workbook(self.draft)
        for row in wb.active.iter_rows(min_row=2):row[2].value="No"
        wb.save(self.draft)
        self.run_score("final")
        self.assertEqual(owner_html.read_bytes(),(self.docs/"Final_Owners_PD1.html").read_bytes())

if __name__=="__main__":
    unittest.main()
