import sys
import tempfile
from pathlib import Path
import shutil
import unittest
from openpyxl import load_workbook
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"app"))
import build_lineups as lineups
import season

class LineupTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        self.inputs=Path(self.tmp.name)/"inputs"; self.inputs.mkdir()
        self.docs=Path(self.tmp.name)/"docs"; self.docs.mkdir()
        for p in ("ByCoach.xlsx","rosters.xlsx"):
            shutil.copy2(season.INPUT_DIR/p,self.inputs/p)
        shutil.copy2(season.DOCS_DIR/"Team_Names.xlsx",self.docs/"Team_Names.xlsx")
        self.groups=season.load_play_dates()
    def tearDown(self): self.tmp.cleanup()
    def test_centers_and_open_date(self):
        players=["a","b","c","d","e"]
        roster={"a":("ALA","G"),"b":("ARK","G"),"c":("MSST","C"),"d":("FLA","C"),"e":("OU","G")}
        self.assertEqual(lineups.audit(players,roster,{"ALA","ARK","MSST","FLA","OU"}),[])
        result=lineups.audit(players,roster,{"ALA","ARK","FLA","OU"})
        self.assertEqual(result,["c (MSST) has an open date"])
        roster["d"]=("FLA","G")
        self.assertIn("Only 4 guards and 1 forwards",lineups.audit(players,roster,{"ALA","ARK","MSST","FLA","OU"})[0])
    def test_first_submission_is_pending_for_other_owners(self):
        stars=["Amari Allen","Alex Condon","Michael Ruzic","Ilias Kamardine","Narcisse Ngoy"]
        self.assertTrue(lineups.submit(2,"Hal",stars,self.inputs))
        report=lineups.render(2,self.groups,self.inputs,self.docs)
        self.assertEqual(report["received"],1)
        self.assertEqual(len(report["pending"]),6)
        self.assertEqual(report["issues"],{})
        html=(self.docs/"current_lineups.html").read_text()
        self.assertEqual(html.count("Pending lineup"),6)
        self.assertIn("Amari Allen",html)
        self.assertNotIn("Rueben Chinyelu",html)
        self.assertFalse(lineups.submit(2,"Hal",stars,self.inputs))
        with self.assertRaises(ValueError):lineups.submit(2,"Booz",stars,self.inputs)
        with self.assertRaises(ValueError):lineups.submit(2,"Hal",[stars[0]]*5,self.inputs)
    def test_historical_submission_does_not_move_current_back(self):
        stars=["Amari Allen","Alex Condon","Michael Ruzic","Ilias Kamardine","Narcisse Ngoy"]
        lineups.submit(2,"Hal",stars,self.inputs)
        lineups.render(2,self.groups,self.inputs,self.docs)
        lineups.submit(1,"Hal",stars,self.inputs)
        lineups.render(1,self.groups,self.inputs,self.docs)
        self.assertIn("PD2 Lineups",(self.docs/"current_lineups.html").read_text())
        self.assertIn("Lineups_PD1.html",(self.docs/"current_lineups.html").read_text())
        self.assertIn("PD1 Lineups",(self.docs/"Lineups_PD1.html").read_text())
if __name__=="__main__": unittest.main()
