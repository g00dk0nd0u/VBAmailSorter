import argparse
import json
import os
from pathlib import Path
import platform
import sys
import importlib.util
import logging
from .core import Review
from .outlook import Outlook

def diagnose():
    result={"python":sys.version.split()[0],"platform":platform.system(),"pywin32":importlib.util.find_spec("win32com") is not None,"tkinter":importlib.util.find_spec("tkinter") is not None}
    try:
        a=Outlook()
        result.update(outlook=True,folders=len(a.folders()),read_messages=len(a.inbox()))
    except Exception as exc:
        result.update(outlook=False,error=type(exc).__name__)
    print(json.dumps(result,ensure_ascii=False))
    return 0 if result["outlook"] else 1

def gui(review):
    import tkinter as tk
    from tkinter import ttk,messagebox
    root=tk.Tk(); root.title("MailSorter / Dry Run"); root.geometry("1040x620")
    top=ttk.Frame(root); top.pack(fill="x")
    columns=("subject","destination","reason","status")
    tree=ttk.Treeview(root,columns=columns,show="headings",selectmode="extended")
    for c,label,width in zip(columns,("件名","移動先","根拠","状態"),(370,350,140,110)):
        tree.heading(c,text=label);tree.column(c,width=width)
    scroll=ttk.Scrollbar(root,orient="vertical",command=tree.yview);tree.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right",fill="y");tree.pack(fill="both",expand=True)
    status=tk.StringVar()
    ttk.Label(root,textvariable=status).pack(fill="x")
    choices=review.a.folders()
    labels={"自動予測":("AUTO",None),"候補なし（移動しない）":("NONE",None)}
    labels.update({v+" ["+k[-8:]+"]":("FOLDER",k) for k,v in choices.items()})
    dest=ttk.Combobox(top,values=list(labels),state="readonly",width=40); dest.current(0)
    def refresh():
        tree.delete(*tree.get_children())
        for r in review.rows():
            tree.insert("", "end",iid=r["id"],values=(r["subject"],choices.get(review.effective(r),"(no candidate)"),r["reason"],"KEEP" if r["state"]=="review" and r["reviewed_flag"]==2 else "要確認" if r["state"]=="review" and r["reviewed_flag"] not in (0,1) else r["state"]))
        status.set(str(review.metrics()))
    def action(fn):
        try: fn();refresh()
        except Exception as e: logging.exception("Operation failed"); messagebox.showerror("MailSorter",type(e).__name__+": "+str(e))
    ttk.Button(top,text="1 予測 / 再開",command=lambda:action(review.prepare)).pack(side="left")
    dest.pack(side="left",padx=4)
    ttk.Button(top,text="2 選択メール修正",command=lambda:action(lambda:review.edit(tree.selection(),*labels[dest.get()]))).pack(side="left")
    def finalize():
        n=sum(r["state"]=="review" and bool(review.effective(r)) for r in review.rows())
        if n and messagebox.askyesno("確定","候補 "+str(n)+" 件を再検証し、KEEP等を除いて移動します。実行しますか？"):
            result=review.finalize(True);messagebox.showinfo("結果",str(result))
    ttk.Button(top,text="3 確定（移動）",command=lambda:action(finalize)).pack(side="left")
    def retry():
        if messagebox.askyesno("復旧","エラーのメールが元の受信トレイに存在する場合のみレビューに戻します。移動しません。"):
            for item in tree.selection(): review.recover_pending(item)
    ttk.Button(root,text="選択した未確定エラーを復旧",command=lambda:action(retry)).pack(side="left")
    def acknowledge():
        if messagebox.askyesno("手動確認","Outlookで元・移動先を確認済みですか？ 未確定状態を解決済みに記録します（移動・学習なし）。"):
            for item in tree.selection(): review.acknowledge_pending(item,True)
    ttk.Button(root,text="未確定エラーを手動確認済みにする",command=lambda:action(acknowledge)).pack(side="left")
    ttk.Button(root,text="レビュー終了（移動なし）",command=lambda:action(lambda:review.end(messagebox.askyesno("終了","レビューを終了しますか？")))).pack(side="right")
    refresh();root.mainloop()

def main():
    p=argparse.ArgumentParser()
    p.add_argument("--diagnose",action="store_true",help="Read-only environment and inbox check")
    p.add_argument("--data-dir",type=Path,default=Path(os.environ.get("LOCALAPPDATA",str(Path.home())))/"OutlookMailSorterPython")
    args=p.parse_args()
    if args.diagnose: return diagnose()
    args.data_dir.mkdir(parents=True,exist_ok=True)
    logging.basicConfig(filename=args.data_dir/"mail-sorter.log",level=logging.INFO,format="%(asctime)s %(levelname)s %(message)s")
    config=args.data_dir/"config.json"
    if not config.exists(): config.write_text(json.dumps({"schema":1,"dry_run":True}),encoding="utf8")
    elif json.loads(config.read_text(encoding="utf8"))!={"schema":1,"dry_run":True}: raise ValueError("Unsupported or unsafe config")
    import msvcrt
    # Windows process lock avoids simultaneous finalize from two app windows.
    with open(args.data_dir/"instance.lock","a+b") as lock:
        lock.seek(0);lock.write(b"0");lock.flush();lock.seek(0)
        msvcrt.locking(lock.fileno(),msvcrt.LK_NBLCK,1)
        try:
            r=Review(args.data_dir/"review.sqlite3",Outlook())
            try: gui(r)
            finally:r.close()
        finally:
            lock.seek(0);msvcrt.locking(lock.fileno(),msvcrt.LK_UNLCK,1)
    return 0
if __name__=="__main__": sys.exit(main())
