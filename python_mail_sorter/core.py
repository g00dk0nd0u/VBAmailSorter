"""Outlook-independent port of VBA predictor v5 and local review workflow."""
from dataclasses import dataclass
from datetime import datetime, timedelta
from collections import defaultdict
import math
import re
import sqlite3
import json
import logging

@dataclass(frozen=True)
class Mail:
    id: str
    subject: str
    topic: str = ""
    sender: str = ""
    to: str = ""
    cc: str = ""
    received: str = ""
    flag: int = 0
    identity: str = ""
    legacy_batch: str = ""
    legacy_prediction: str = ""
    legacy_signature: str = ""

def sortable(s):
    s = s.lower()
    return s == "ipm.note" or any(s.startswith(p) and len(s) > len(p) for p in ("ipm.note.", "ipm.schedule.meeting."))

def ws(s):
    return " ".join(s.translate({**{i: i-0xfee0 for i in range(0xff01,0xff5f)},0x3000:32}).lower().split())

def address(s):
    s = ws(s)
    m = re.search(r"<([^>]+)>", s)
    return (m.group(1) if m else s).replace(" ", "")

def jp(c):
    n = ord(c)
    return any(a <= n <= b for a,b in ((0x3040,0x30ff),(0x3400,0x4dbf),(0x4e00,0x9fff),(0xff66,0xff9f)))

def subject(s):
    s=ws(s)
    while re.match(r"^(re|fw|fwd):",s):
        s=re.sub(r"^(re|fw|fwd):","",s).strip()
    return ws("".join(c if jp(c) or c in "abcdefghijklmnopqrstuvwxyz0123456789-_.@" else " " for c in s))

def tokens(s):
    result={}
    for part in subject(s).split():
        if len(part)<2: continue
        result[part]=None
        for run in re.findall(r"[\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uff66-\uff9f]+",part):
            for n in (2,3):
                for i in range(len(run)-n+1):
                    result[run[i:i+n]]=None
    return list(result)[:64]

def features(m):
    keys=[("prior","*"),("subject",subject(m.subject)),("topic",subject(m.topic)),("sender",address(m.sender))]
    for kind, value in (("to",m.to),("cc",m.cc)):
        keys.extend((kind,address(p)) for p in value.split(";"))
        keys.append((kind+"list",";".join(a for p in value.replace(",",";").split(";") if (a:=address(p)))))
    keys.extend(("token",x) for x in tokens(m.subject))
    return list(dict.fromkeys((k,v) for k,v in keys if v))

def recent(m, now):
    try:
        d=datetime.fromisoformat(m.received).replace(tzinfo=None)
    except ValueError:
        return None
    now=now.replace(tzinfo=None)
    if d < now-timedelta(days=30): return None
    return math.exp(-max(0,(now.date()-d.date()).days)/30)

def model(records, now, corrections):
    out=defaultdict(lambda: defaultdict(float))
    for f,m in records:
        w=recent(m,now)
        if w is None: continue
        if (f,m.id) in corrections: w*=5
        for key in features(m): out[key][f]+=w
    return out

@dataclass(frozen=True)
class Prediction:
    dest: str | None
    reason: str
    score: float

def predict(m, index):
    content,people,prior,exact,topic,ts,tc=[defaultdict(float) for _ in range(7)]
    weights={"subject":7,"topic":4,"sender":1.2,"to":.45,"cc":.45,"tolist":.3,"cclist":.3,"prior":.4}
    for k,v in features(m):
        for f,s in index.get((k,v),{}).items():
            s=s/(s+2)
            if k=="subject": exact[f]=7*s
            elif k=="topic": topic[f]=4*s
            elif k=="token": ts[f]+=s; tc[f]+=1
            elif k=="prior": prior[f]+=weights[k]*s
            else: people[f]+=weights[k]*s
    for f in exact.keys()|topic.keys()|ts.keys():
        content[f]=min(9,max(exact[f],topic[f])+(2.5*ts[f]/tc[f] if tc[f] else 0))
    ranked=sorted(content,key=lambda f:(-content[f],f))
    if not ranked: return Prediction(None,"no-content",0)
    f=ranked[0]
    total=lambda k:content[k]+min(2,people[k])+min(.4,prior[k])
    if content[f]<3.5: return Prediction(None,"no-content",total(f))
    if content[f]<4: return Prediction(None,"weak",total(f))
    tied=[k for k in ranked if content[f]-content[k]<1]
    if len(tied)>1:
        tied.sort(key=lambda k:(-total(k),k))
        f=tied[0]
        if total(f)-total(tied[1])<1: return Prediction(None,"ambiguous",total(f))
    return Prediction(f,"candidate",total(f))

class Review:
    """Dedicated SQLite store. Never writes mail until explicit finalize(True)."""
    def __init__(self, path, adapter):
        self.a=adapter
        self.db=sqlite3.connect(path)
        self.db.row_factory=sqlite3.Row
        self.db.executescript("""
        CREATE TABLE IF NOT EXISTS rows(id TEXT PRIMARY KEY, subject TEXT, automatic TEXT, reason TEXT, mode TEXT DEFAULT 'AUTO', manual TEXT, state TEXT DEFAULT 'review', result TEXT, reviewed_flag INTEGER DEFAULT -1);
        CREATE TABLE IF NOT EXISTS corrections(folder TEXT, id TEXT, PRIMARY KEY(folder,id));
        CREATE TABLE IF NOT EXISTS cached(scope TEXT PRIMARY KEY, stamp TEXT, data TEXT);
        CREATE TABLE IF NOT EXISTS tracked(identity TEXT PRIMARY KEY, prediction TEXT, observed TEXT);
        CREATE TABLE IF NOT EXISTS audit(at TEXT, id TEXT, event TEXT, detail TEXT);
        CREATE TABLE IF NOT EXISTS meta(key TEXT PRIMARY KEY, value TEXT);
        """)
        if not any(r[1]=='reviewed_flag' for r in self.db.execute('PRAGMA table_info(rows)')):
            with self.db: self.db.execute('ALTER TABLE rows ADD COLUMN reviewed_flag INTEGER DEFAULT -1')
        self.scope=adapter.scope
        old=self.db.execute("SELECT value FROM meta WHERE key='scope'").fetchone()
        if old and old[0]!=self.scope: raise ValueError("Database belongs to another source folder")
        with self.db: self.db.execute("INSERT OR IGNORE INTO meta VALUES('scope',?)",(self.scope,))
    def close(self):
        self.db.close()
    def rows(self):
        return list(self.db.execute("SELECT * FROM rows ORDER BY rowid"))
    def index(self, now, force=False):
        row=self.db.execute("SELECT stamp,data FROM cached WHERE scope=?",(self.scope,)).fetchone()
        if row and not force and now-datetime.fromisoformat(row[0])<timedelta(hours=72):
            return {(k,v):d for k,v,d in json.loads(row[1])}
        records=self.a.history(now)
        corrections={(r[0],r[1]) for r in self.db.execute("SELECT folder,id FROM corrections")}
        # Only a uniquely identifiable, previously reviewed message that is no
        # longer in the source may contribute learned correction evidence.
        # Copy/duplicate ambiguity, stale markers and old records fail closed.
        matches=defaultdict(list)
        for f,m in records:
            if m.identity: matches[m.identity].append((f,m))
        in_source={m.identity for m in self.a.inbox() if m.identity}
        for t in self.db.execute("SELECT * FROM tracked"):
            if t["identity"] in in_source: continue
            candidates=matches.get(t["identity"],[])
            if len(candidates)==1:
                f,m=candidates[0]
                if f!=t["prediction"]: corrections.add((f,m.id))
        store=self.scope.split("|",1)[0]
        for f,m in records:
            # Import only acknowledged legacy corrections. Never write VBA properties.
            actual=store+"|"+f
            predicted=m.legacy_prediction
            if (m.legacy_batch and predicted.startswith(store+"|") and predicted!=actual
                and m.legacy_signature=="\t".join((m.legacy_batch,predicted,actual))):
                corrections.add((f,m.id))
        index=model(records,now,corrections)
        with self.db:
            self.db.execute("INSERT OR REPLACE INTO cached VALUES(?,?,?)",(self.scope,now.isoformat(),json.dumps([(k,v,d) for (k,v),d in index.items()])))
        return index
    def prepare(self, now=None):
        if self.rows(): return self.rows()
        now=now or datetime.now()
        index=self.index(now)
        messages=self.a.inbox()
        identity_counts=defaultdict(int)
        for m in messages:
            if m.identity: identity_counts[m.identity]+=1
        with self.db:
            for m in messages:
                p=predict(m,index)
                self.db.execute("INSERT INTO rows(id,subject,automatic,reason,reviewed_flag) VALUES(?,?,?,?,?)",(m.id,m.subject,p.dest,p.reason,m.flag))
                if m.identity and identity_counts[m.identity]==1:
                    self.db.execute("INSERT OR REPLACE INTO tracked VALUES(?,?,?)",(m.identity,p.dest,now.isoformat()))
        return self.rows()
    def edit(self, ids, mode, folder=None):
        if mode not in ("AUTO","FOLDER","NONE"): raise ValueError("Invalid mode")
        if mode=="FOLDER" and folder not in self.a.folders(): raise ValueError("Invalid folder")
        with self.db:
            self.db.executemany("UPDATE rows SET mode=?,manual=? WHERE id=? AND state='review'",[(mode,folder,i) for i in ids])
    @staticmethod
    def effective(r):
        return r["automatic"] if r["mode"]=="AUTO" else r["manual"] if r["mode"]=="FOLDER" else None
    def finalize(self, confirmed=False):
        if not confirmed: return {"dry_run":True}
        counts=defaultdict(int)
        for r in self.rows():
            if r["state"]!="review": continue
            dest=self.effective(r)
            try:
                m=self.a.current(r["id"])
                if m is None:
                    self._state(r["id"],"absent"); counts["absent"]+=1
                    with self.db: self.db.execute("DELETE FROM cached WHERE scope=?",(self.scope,))
                    continue
                with self.db: self.db.execute("UPDATE rows SET reviewed_flag=? WHERE id=?",(m.flag,m.id))
                if m.flag not in (0,1) or not dest or dest not in self.a.folders():
                    counts["keep_or_skip"]+=1; continue
                # Persist intent before the COM call; interrupted intents are never retried blindly.
                self._state(m.id,"pending",dest)
                new_id=self.a.move(m.id,dest)
            except Exception as exc:
                logging.warning("Finalize item failed: %s",type(exc).__name__)
                counts["error"]+=1
                continue
            # Transaction: outcome and correction together. A pending row remains on post-move failure.
            with self.db:
                self.db.execute("UPDATE rows SET state='moved',result=? WHERE id=?",(new_id,m.id))
                if not m.identity and r["mode"]=="FOLDER" and dest!=r["automatic"]:
                    self.db.execute("INSERT OR IGNORE INTO corrections VALUES(?,?)",(dest,new_id))
                self.db.execute("DELETE FROM cached WHERE scope=?",(self.scope,))
                self._audit(m.id,"moved",dest)
            counts["moved"]+=1
        return dict(counts)
    def _state(self, id, state, result=None):
        with self.db:
            self.db.execute("UPDATE rows SET state=?,result=? WHERE id=?",(state,result,id))
            self._audit(id,state,result)
    def _audit(self,id,event,detail=None):
        self.db.execute("INSERT INTO audit VALUES(?,?,?,?)",(datetime.now().isoformat(),id,event,detail))
    def recover_pending(self,id):
        # No blind retry if the source ID vanished (a move may have succeeded).
        r=self.db.execute("SELECT state FROM rows WHERE id=?",(id,)).fetchone()
        if r and r[0]=="pending" and self.a.current(id) is not None:
            self._state(id,"review")
            return True
        return False
    def acknowledge_pending(self,id,confirmed=False):
        if not confirmed: return False
        r=self.db.execute("SELECT state FROM rows WHERE id=?",(id,)).fetchone()
        if r and r[0]=="pending":
            self._state(id,"manually_resolved")
            return True
        return False
    def end(self, confirmed=False):
        if confirmed:
            if any(r["state"]=="pending" for r in self.rows()): raise RuntimeError("Unresolved move; inspect source and destination first")
            with self.db:
                for r in self.rows(): self._audit(r["id"],"review_closed",r["state"])
                self.db.execute("DELETE FROM rows")
                self.db.execute("DELETE FROM cached WHERE scope=?",(self.scope,))
    def metrics(self):
        rows=self.rows()
        return {"reviewed":len(rows),"candidate":sum(bool(r["automatic"]) for r in rows),
                "manual":sum(r["mode"]!="AUTO" for r in rows),
                "changed_destination":sum(r["mode"]=="FOLDER" and r["manual"]!=r["automatic"] for r in rows),
                "pending":sum(r["state"]=="pending" for r in rows)}
