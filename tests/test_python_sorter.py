import tempfile
import unittest
from types import SimpleNamespace
from python_mail_sorter.outlook import Outlook
from datetime import datetime,timedelta
from dataclasses import replace
from pathlib import Path
from python_mail_sorter.core import Mail, Review, model, predict, subject, tokens, sortable

NOW=datetime(2026,12,30,12)
def mail(i,subject="Project Alpha",**kwargs):
    return Mail(str(i),subject,received=NOW.isoformat(),**kwargs)
class Mock:
    scope="store|inbox"
    def __init__(self):
        self.messages={str(i):mail(i, "Project Alpha" if i<20 else "Unknown") for i in range(120)}
        self.records=[("a",mail("h"+str(i))) for i in range(5)]
        self.moves=[]
        self.fail=None
    def folders(self):return {"a":"Archive/Alpha","b":"Archive/Beta"}
    def inbox(self):return list(self.messages.values())
    def history(self,now):return list(self.records)
    def current(self,i):return self.messages.get(i)
    def move(self,i,f):
        if i==self.fail: raise RuntimeError("injected")
        m=self.messages.pop(i); new=replace(m,id="new"+i)
        self.records.append((f,new)); self.moves.append((i,f))
        return new.id
class TestPredictor(unittest.TestCase):
    def test_normalization(self):
        self.assertEqual(subject("ＦＷ： Re:  ＡＢＣ、図面"),"abc 図面")
        self.assertIn("図面",tokens("建築図面確認"))
        self.assertIn("図面確",tokens("建築図面確認"))
        self.assertLessEqual(len(tokens("建築設計検討資料図面確認構造設備電気機械消防避難安全計画敷地法規建築基準法道路斜線日影"*3)),64)
    def test_meeting(self):
        for c in ("IPM.Note","IPM.Note.Custom","IPM.Schedule.Meeting.Request","IPM.Schedule.Meeting.Canceled","IPM.Schedule.Meeting.Resp.Pos","IPM.Schedule.Meeting.Forward.Notification"):
            self.assertTrue(sortable(c))
        self.assertFalse(sortable("IPM.Appointment"))
    def test_prior_never_decides(self):
        self.assertIsNone(predict(mail(1,"unknown"),model([("a",mail(i)) for i in range(100)],NOW,set())).dest)
    def test_ambiguity(self):
        records=[(f,mail(f+str(i))) for f in ("a","b") for i in range(8)]
        self.assertEqual(predict(mail("x"),model(records,NOW,set())).reason,"ambiguous")
    def test_5x_and_30d(self):
        m=mail(1)
        old=replace(mail(2),received=(NOW-timedelta(days=31)).isoformat())
        n=model([("a",m),("b",old)],NOW,{("a","1")})
        self.assertEqual(n[("prior","*")],{"a":5})
    def test_single_candidate(self):
        self.assertEqual(predict(mail(1),model([("a",mail(i)) for i in range(5)],NOW,set())).dest,"a")
class TestReview(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.path=Path(self.tmp.name)/"test.db";self.a=Mock();self.r=Review(self.path,self.a)
    def tearDown(self):self.r.close();self.tmp.cleanup()
    def test_partial_and_resume(self):
        self.r.prepare(NOW)
        self.assertEqual(self.r.metrics()["candidate"],20)
        self.assertEqual(self.r.finalize(),{"dry_run":True})
        self.assertEqual(self.a.moves,[])
        self.assertEqual(self.r.finalize(True)["moved"],20)
        self.r.edit([str(i) for i in range(20,30)],"FOLDER","b")
        self.r.close();self.r=Review(self.path,self.a)
        self.r.prepare(NOW);self.assertEqual(self.r.finalize(True)["moved"],10)
        self.assertNotIn("moved",self.r.finalize(True))
        self.assertEqual(len(self.a.moves),30)
        self.assertEqual(self.r.db.execute("SELECT COUNT(*) FROM corrections").fetchone()[0],10)
    def test_keep_new_arrival_invalid(self):
        self.r.prepare(NOW)
        self.a.messages["0"]=replace(self.a.messages["0"],flag=2)
        self.a.messages["1"]=replace(self.a.messages["1"],flag=1)
        self.a.messages["new"]=mail("new")
        self.r.edit(["2"],"NONE")
        self.assertEqual(self.r.finalize(True)["moved"],18)
        self.assertNotIn(("0","a"),self.a.moves)
        self.assertIn(("1","a"),self.a.moves)
        self.assertIn("new",self.a.messages)
        self.assertIn("2",self.a.messages)
    def test_manual_restore_validation(self):
        self.r.prepare(NOW);self.r.edit(["4"],"FOLDER","b");self.r.prepare(NOW)
        self.assertEqual(self.r.effective(self.r.rows()[4]),"b")
        self.r.edit(["4"],"AUTO");self.assertEqual(self.r.effective(self.r.rows()[4]),"a")
        with self.assertRaises(ValueError): self.r.edit(["4"],"FOLDER","not-a-folder")
        self.assertEqual(self.a.moves,[])
    def test_failure_and_recovery(self):
        self.r.prepare(NOW);self.a.fail="1";self.assertEqual(self.r.finalize(True)["error"],1)
        self.assertEqual(self.r.metrics()["pending"],1)
        self.assertNotIn("moved",self.r.finalize(True))
        self.assertTrue(self.r.recover_pending("1"))
        self.a.fail=None; self.assertEqual(self.r.finalize(True)["moved"],1)
    def test_missing_source_not_retried(self):
        self.r.prepare(NOW);self.r._state("1","pending","a");self.a.messages.pop("1")
        self.assertFalse(self.r.recover_pending("1"))
        with self.assertRaises(RuntimeError): self.r.end(True)
    def test_source_scope(self):
        self.a.scope="different"
        with self.assertRaises(ValueError):Review(self.path,self.a)
    def test_external_manual_correction_unique_identity(self):
        self.a.messages["0"]=replace(self.a.messages["0"],identity="unique")
        self.r.prepare(NOW)
        m=self.a.messages.pop("0")
        self.a.records.append(("b",replace(m,id="changed")))
        self.r.finalize(True)
        idx=self.r.index(NOW,True)
        self.assertEqual(idx[("prior","*")]["b"],5)
        # A subsequent corrected location replaces the old contribution.
        self.a.records=[(f,m) for f,m in self.a.records if m.identity!="unique"]
        self.a.records.append(("a",replace(m,id="changed-again")))
        idx=self.r.index(NOW,True)
        self.assertNotIn("b",idx[("prior","*")])
    def test_duplicate_identity_no_boost(self):
        self.a.messages["0"]=replace(self.a.messages["0"],identity="duplicate")
        self.r.prepare(NOW)
        m=self.a.messages.pop("0")
        self.a.records.extend([("b",replace(m,id="x")),("b",replace(m,id="y"))])
        idx=self.r.index(NOW,True)
        self.assertEqual(idx[("prior","*")]["b"],2)
    def test_legacy_confirmed_signature_only(self):
        m=replace(mail("x"),legacy_batch="batch",legacy_prediction="store|a",
                  legacy_signature="batch\tstore|a\tstore|b")
        self.a.records.append(("b",m))
        self.a.records.append(("b",replace(m,id="y",legacy_signature="")))
        self.assertEqual(self.r.index(NOW,True)[("prior","*")]["b"],6)
    def test_pending_acknowledgment_does_not_move(self):
        self.r.prepare(NOW)
        self.r._state("1","pending","a")
        self.assertFalse(self.r.acknowledge_pending("1"))
        self.assertTrue(self.r.acknowledge_pending("1",True))
        self.assertEqual(self.a.moves,[])
    def test_model_cache(self):
        self.r.index(NOW);self.a.records=[]
        self.assertEqual(self.r.index(NOW+timedelta(hours=71))[("prior","*")]["a"],5)
        self.assertEqual(self.r.index(NOW+timedelta(hours=73)),{})
class TestOutlookMoveBoundary(unittest.TestCase):
    def setUp(self):
        from unittest.mock import Mock
        self.a=Outlook.__new__(Outlook)
        self.a.store="store"
        self.a.source=SimpleNamespace(EntryID="inbox",StoreID="store")
        self.a.folders=lambda: {"a":"Alpha"}
        self.folder=SimpleNamespace(EntryID="a",StoreID="store",DefaultItemType=0)
        self.item=SimpleNamespace(Parent=self.a.source,EntryID="id",MessageClass="IPM.Note",
                                  FlagStatus=0,Subject="sample",ReceivedTime=NOW,Move=Mock())
        self.item.Move.return_value=SimpleNamespace(Parent=self.folder,EntryID="newid")
        self.a.ns=SimpleNamespace(GetItemFromID=lambda i,s:self.item,GetFolderFromID=lambda i,s:self.folder)
    def test_move_valid(self):
        self.assertEqual(self.a.move("id","a"),"newid")
        self.item.Move.assert_called_once_with(self.folder)
    def test_keep_never_move(self):
        self.item.FlagStatus=2
        with self.assertRaises(RuntimeError):self.a.move("id","a")
        self.item.Move.assert_not_called()
    def test_unknown_flag_never_move(self):
        del self.item.FlagStatus
        with self.assertRaises(RuntimeError):self.a.move("id","a")
        self.item.Move.assert_not_called()
    def test_cross_store_destination_never_move(self):
        self.folder.StoreID="other"
        with self.assertRaises(RuntimeError):self.a.move("id","a")
        self.item.Move.assert_not_called()
    def test_meeting_request_metadata(self):
        self.item.MessageClass="IPM.Schedule.Meeting.Request"
        self.assertEqual(self.a.current("id").subject,"sample")
        self.assertEqual(self.a.move("id","a"),"newid")
    def test_reject_calendar(self):
        self.item.MessageClass="IPM.Appointment"
        with self.assertRaises(RuntimeError):self.a.move("id","a")
        self.item.Move.assert_not_called()
if __name__=="__main__":unittest.main()
