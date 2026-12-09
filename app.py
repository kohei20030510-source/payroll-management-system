"""Windows/macOS/Linuxで動くローカルGUI。python app.py で起動。"""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from datetime import date
from payroll import calculate, export_excel

BASE=Path(__file__).resolve().parent
class App(tk.Tk):
    def __init__(self):
        super().__init__(); self.title('勤怠・給与集計 Python試作版');self.geometry('1100x760');self.minsize(820,620); self.result=None
        self.style=ttk.Style(self);self.style.configure('Treeview',rowheight=25);self.style.configure('Title.TLabel',font=('Yu Gothic UI',15,'bold'))
        f=ttk.Frame(self,padding=16);f.pack(fill='both',expand=True)
        ttk.Label(f,text='勤怠・給与集計',style='Title.TLabel').pack(anchor='w');ttk.Label(f,text='試作版：授業予定を含む暫定給与です。実際の給与確定には使用しないでください。').pack(anchor='w',pady=(4,10))
        inputs=ttk.LabelFrame(f,text='1. ファイルと集計条件',padding=10);inputs.pack(fill='x');inputs.columnconfigure(1,weight=1)
        self.files={}
        for i,(key,label) in enumerate([('seats','座席一覧CSV'),('punches','入退室記録CSV'),('rates','講師設定CSV'),('contracts','生徒契約CSV（任意）'),('manual','手入力CSV（任意）')]):
            var=tk.StringVar();self.files[key]=var;ttk.Label(inputs,text=label).grid(row=i,column=0,sticky='w',pady=2);ttk.Entry(inputs,textvariable=var).grid(row=i,column=1,sticky='ew',padx=6);ttk.Button(inputs,text='参照',command=lambda v=var:self.choose(v)).grid(row=i,column=2)
        opts=ttk.Frame(inputs);opts.grid(row=5,column=0,columnspan=3,sticky='w',pady=8)
        self.params={}
        for i,(k,l,default) in enumerate([('month','対象月 (YYYY-MM)',date.today().strftime('%Y-%m')),('campus','教室ID',''),('cutoff','集計基準日',date.today().isoformat()),('allowance','出勤手当 (円)','0')]):
            var=tk.StringVar(value=default);self.params[k]=var;ttk.Label(opts,text=l).grid(row=0,column=i*2,sticky='w');ttk.Entry(opts,textvariable=var,width=13).grid(row=1,column=i*2,sticky='w',padx=(0,15))
        buttons=ttk.Frame(f);buttons.pack(fill='x',pady=10)
        ttk.Button(buttons,text='サンプル読込',command=self.sample).pack(side='left');ttk.Button(buttons,text='集計する',command=self.run).pack(side='left',padx=8);self.save=ttk.Button(buttons,text='Excel出力',command=self.export,state='disabled');self.save.pack(side='left')
        self.status=tk.StringVar(value='ファイルを選択するか、サンプルを読み込んでください。');ttk.Label(f,textvariable=self.status).pack(anchor='w',pady=(0,6))
        self.tabs=ttk.Notebook(f);self.tabs.pack(fill='both',expand=True);self.tables={}
        for key,title in [('monthly','月別給与'),('daily','日別勤務'),('detail','授業枠'),('warnings','要確認')]:
            frame=ttk.Frame(self.tabs);self.tabs.add(frame,text=title);frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
            tree=ttk.Treeview(frame,show='headings'); y=ttk.Scrollbar(frame,orient='vertical',command=tree.yview);x=ttk.Scrollbar(frame,orient='horizontal',command=tree.xview);tree.configure(xscrollcommand=x.set,yscrollcommand=y.set);tree.grid(row=0,column=0,sticky='nsew');y.grid(row=0,column=1,sticky='ns');x.grid(row=1,column=0,sticky='ew');self.tables[key]=tree
    def choose(self,var):
        p=filedialog.askopenfilename(filetypes=[('CSV','*.csv'),('すべて','*.*')]);
        if p:var.set(p)
    def sample(self):
        for k,v in self.files.items():v.set(str(BASE/'sample'/f'{k}.csv'))
        for k,v in {'month':'2026-12','campus':'DEMO','cutoff':'2026-12-09','allowance':'100'}.items():self.params[k].set(v)
        self.run()
    def run(self):
        self.result=None;self.save.config(state='disabled')
        for t in self.tables.values():t.delete(*t.get_children())
        try:
            args={k:v.get() or None for k,v in self.files.items()};args.update({k:v.get() for k,v in self.params.items()});self.result=calculate(**args)
            for k,t in self.tables.items():
                rows=self.result[k];headers=list(rows[0]) if rows else ['対象データなし'];t['columns']=headers
                for h in headers:t.heading(h,text=h);t.column(h,width=350 if h=='確認事項' else 130,minwidth=75,stretch=False,anchor='w')
                for row in rows:t.insert('','end',values=[row.get(h,'') for h in headers])
            r=self.result;total=sum(x['支給額（暫定）'] for x in r['monthly']);self.status.set(f"講師 {len(r['monthly'])}人 / 日別 {len(r['daily'])}件 / 暫定支給額 {total:,}円 / 要確認 {len(r['warnings'])}件")
            self.save.config(state='normal')
        except Exception as e:self.result=None;self.status.set('集計できませんでした。入力内容をご確認ください。');messagebox.showerror('入力エラー',str(e))
    def export(self):
        if not self.result:return
        p=filedialog.asksaveasfilename(defaultextension='.xlsx',initialfile=f"給与集計_暫定_{self.result['month']}.xlsx",filetypes=[('Excel','*.xlsx')]);
        if p:
            try:export_excel(self.result,p);messagebox.showinfo('出力完了','Excelファイルを保存しました。')
            except Exception as e:messagebox.showerror('出力エラー',str(e))
if __name__=='__main__':App().mainloop()
