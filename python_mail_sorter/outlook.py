"""Classic Outlook COM only. Read metadata, never body/attachments; Move only on explicit workflow."""
from .core import Mail, sortable
from datetime import timedelta
import hashlib

def safe(item, name, default=""):
    try: return getattr(item,name)
    except Exception: return default

def flag_status(item):
    try: return int(item.FlagStatus)
    except Exception:
        try: return int(item.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x10900003"))
        except Exception: return -1

def property_value(item, schema):
    try: return str(item.PropertyAccessor.GetProperty(schema) or "")
    except Exception: return ""

def metadata(item):
    received=safe(item,"ReceivedTime",None)
    message_id=property_value(item,"http://schemas.microsoft.com/mapi/proptag/0x1035001F").strip()
    identity=hashlib.sha256(message_id.encode("utf8")).hexdigest() if message_id else ""
    prefix="http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/"
    return Mail(str(item.EntryID),str(safe(item,"Subject")),str(safe(item,"ConversationTopic")),
                str(safe(item,"SenderEmailAddress")),str(safe(item,"To")),str(safe(item,"CC")),
                received.replace(tzinfo=None).isoformat() if received else "",flag_status(item),identity,
                property_value(item,prefix+"MailSorterBatchId"),property_value(item,prefix+"MailSorterFolderKey"),
                property_value(item,prefix+"MailSorterLearnedCorrection"))

class Outlook:
    def __init__(self):
        import win32com.client
        self.app=win32com.client.Dispatch("Outlook.Application")
        self.ns=self.app.GetNamespace("MAPI")
        self.source=self.ns.GetDefaultFolder(6)
        self.store=str(self.source.StoreID)
        self.scope=self.store+"|"+str(self.source.EntryID)
    def _eligible(self):
        store=self.source.Store
        excluded={str(self.source.EntryID)}
        for kind in (3,16,23,4,5):
            try: excluded.add(str(store.GetDefaultFolder(kind).EntryID))
            except Exception: pass
        def walk(f):
            if str(f.EntryID) in excluded: return
            if str(f.StoreID)==self.store and f.DefaultItemType==0: yield f
            for child in f.Folders: yield from walk(child)
        for child in store.GetRootFolder().Folders: yield from walk(child)
    def folders(self):
        return {str(f.EntryID):str(f.FolderPath) for f in self._eligible()}
    def _read(self,folder,since=None):
        # Sort newest first and stop at 30-day boundary; do not read bodies.
        items=folder.Items
        if since: items.Sort("[ReceivedTime]", True)
        for item in items:
            if not sortable(str(safe(item,"MessageClass"))): continue
            m=metadata(item)
            if since and m.received and m.received<since.isoformat(): break
            yield m
    def inbox(self):
        return list(self._read(self.source))
    def history(self,now):
        return [(str(f.EntryID),m) for f in self._eligible() for m in self._read(f,now-timedelta(days=30))]
    def current(self,id):
        try: item=self.ns.GetItemFromID(id,self.store)
        except Exception:
            if any(m.id==id for m in self.inbox()): raise RuntimeError("Source lookup failed")
            return None
        if str(item.Parent.StoreID)!=self.store or str(item.Parent.EntryID)!=str(self.source.EntryID) or not sortable(str(safe(item,"MessageClass"))): return None
        m=metadata(item)
        # Cannot confirm protection status: fail closed.
        return m
    def move(self,id,destination):
        m=self.current(id)
        if m is None or m.flag not in (0,1) or destination not in self.folders(): raise RuntimeError("Unsafe/stale move")
        item=self.ns.GetItemFromID(id,self.store)
        folder=self.ns.GetFolderFromID(destination,self.store)
        if str(folder.StoreID)!=self.store or str(folder.EntryID)==str(self.source.EntryID) or folder.DefaultItemType!=0:
            raise RuntimeError("Destination changed")
        if str(item.Parent.StoreID)!=self.store or str(item.Parent.EntryID)!=str(self.source.EntryID) or flag_status(item) not in (0,1):
            raise RuntimeError("Source changed")
        new=item.Move(folder)
        if str(new.Parent.EntryID)!=destination: raise RuntimeError("Move destination unverified")
        return str(new.EntryID)
