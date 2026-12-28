"""Embedded comparison screen. Bounded Tk preview; all I/O and scans on a worker."""
from datetime import datetime
from itertools import islice
from pathlib import Path
from queue import Queue, Empty
import os
import tempfile
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
from fluent_ui import button, SURFACE, INK, MUTED
from comparison import Inventory, from_text, sheet_names, load_files, compare, export_comparison


class ComparisonPanel(ttk.Frame):
    PREVIEW = 250

    def __init__(self,parent):
        super().__init__(parent,style='Card.TFrame',padding=6)
        self.win=self.winfo_toplevel()
        self.sides=[Inventory(),Inventory()]
        self.report=None
        self.busy=False
        self.controls=[]
        ttk.Label(self,text='Сравнение кодов маркировки',style='Title.TLabel').pack(fill='x',pady=(0,3))
        body=ttk.Frame(self)
        body.pack(fill='both',expand=True)
        for col in (0,1):
            body.columnconfigure(col,weight=1,uniform='lists')
        body.rowconfigure(0,weight=1)
        self.editors=[]
        self.details=[]
        for i,title in enumerate(('Список №1 — УПД','Список №2 — Факт')):
            side=ttk.Frame(body,style='Card.TFrame',padding=5)
            side.grid(row=0,column=i,sticky='nsew',padx=2)
            ttk.Label(side,text=title,style='CompactTitle.TLabel').pack(fill='x')
            add=button(side,'Добавить Excel / TXT',command=lambda i=i:self.add_files(i),
                       style='SoftGreen.TButton',icon='excel')
            add.pack(fill='x',pady=(3,2))
            controls=ttk.Frame(side)
            controls.pack(fill='x')
            paste=button(controls,'Вставить из буфера',command=lambda i=i:self.paste(i),style='Compact.TButton')
            clear=button(controls,'Очистить',command=lambda i=i:self.clear(i),style='Compact.TButton')
            paste.pack(side='left',fill='x',expand=True,padx=(0,2))
            clear.pack(side='right')
            self.controls.extend((add,paste,clear))
            detail=ttk.Label(side,text='Нет данных',style='Compact.TLabel',foreground=MUTED)
            detail.pack(side='bottom',fill='x',pady=(2,0))
            editor=ScrolledText(side,height=3,width=16,font=('Consolas',10),wrap='none',
                                relief='flat',bd=0,padx=4,pady=4,background='#FFFFFF',
                                foreground=INK,state='disabled')
            editor.pack(fill='both',expand=True,pady=3)
            def paste_event(event,i=i):
                self.paste(i)
                return 'break'
            editor.bind('<<Paste>>',paste_event)
            editor.bind('<Control-KeyPress>',lambda e,i=i: paste_event(e,i) if e.keycode==86 or e.keysym.lower() in ('v','cyrillic_em') else None)
            menu=tk.Menu(editor,tearoff=False)
            menu.add_command(label='Вставить',command=lambda i=i:self.paste(i))
            menu.add_command(label='Копировать',command=lambda e=editor:e.event_generate('<<Copy>>'))
            editor.bind('<Button-3>',lambda e,m=menu:m.tk_popup(e.x_root,e.y_root))
            editor.tag_configure('left',foreground='#B42318')
            editor.tag_configure('right',foreground='#986000')
            self.editors.append(editor); self.details.append(detail)
        self.run_button=button(self,'Сравнить коды маркировки',command=self.run,style='Green.TButton')
        self.run_button.pack(fill='x',pady=4)
        self.controls.append(self.run_button)
        metrics=ttk.Frame(self)
        metrics.pack(fill='x')
        self.metrics=[]
        for i,(label,bg,fg) in enumerate((
            ('Совпадают','#DDF2E5','#166534'),('Только в УПД','#FCE2DF','#B42318'),
            ('Только по факту','#FFF0C4','#926000'))):
            metrics.columnconfigure(i,weight=1,uniform='metric')
            surface=tk.Frame(metrics,bg=bg,padx=4,pady=3)
            surface.grid(row=0,column=i,sticky='nsew',padx=2)
            tk.Label(surface,text=label,bg=bg,fg=fg,font=('Segoe UI',9)).pack()
            count=tk.Label(surface,text='0',bg=bg,fg=fg,font=('Segoe UI',16,'bold'))
            count.pack()
            self.metrics.append(count)
        self.status=tk.StringVar(master=self.win,value='Добавьте два списка. Сравнение без интернета и раскрытия КИТУ.')
        self.status_label=ttk.Label(self,textvariable=self.status,style='Compact.TLabel',foreground=MUTED,wraplength=600)
        self.status_label.pack(fill='x',pady=3)
        self.bind('<Configure>',self.resize)
        self.save_button=button(self,'Сохранить результат в Excel',command=self.save,icon='excel',state='disabled')
        self.save_button.pack(fill='x')
        self.update_controls()

    def resize(self,event):
        width=max(160,event.width-12)
        if int(self.status_label.cget('wraplength'))!=width:
            self.status_label.configure(wraplength=width)

    def update_controls(self):
        for widget in self.controls:
            widget.configure(state='disabled' if self.busy else 'normal')
        self.run_button.configure(state='normal' if not self.busy and all(s.codes for s in self.sides) else 'disabled')
        self.save_button.configure(state='normal' if not self.busy and self.report is not None else 'disabled')

    def invalidate(self):
        self.report=None
        for metric in self.metrics:
            metric.configure(text='0')
        self.update_controls()

    def refresh_preview(self,i):
        side=self.sides[i]
        editor=self.editors[i]
        editor.configure(state='normal')
        editor.delete('1.0','end')
        # Partition preview into tagged lines. Never add thousands of individual
        # Tk widgets or text tags on a 100k-code list.
        other=self.sides[1-i].codes
        for code in islice(side.codes,self.PREVIEW):
            tag=('left' if i==0 else 'right') if self.report is not None and code not in other else ''
            editor.insert('end',code.replace('\x1d','<GS>')+'\n',tag)
        editor.configure(state='disabled')
        n=len(side.codes)
        self.details[i].configure(text=f'Кодов: {n} · Дубли: {side.repeats} · Пропущено: {side.invalid}\n'
                                       f'Источников: {len(side.sources)} · Показано: {min(n,self.PREVIEW)} из {n}')

    def work(self,operation,done,message):
        if self.busy:
            return
        self.busy=True
        self.update_controls()
        self.status.set(message)
        answers=Queue()
        def worker():
            try:
                answers.put((True,operation()))
            except Exception as exc:
                answers.put((False,str(exc)))
        threading.Thread(target=worker,daemon=True).start()
        def poll():
            try:
                ok,value=answers.get_nowait()
            except Empty:
                self.after(80,poll)
                return
            self.busy=False
            self.update_controls()
            if ok:
                done(value)
            else:
                self.status.set('Ошибка: '+value)
        poll()

    def _loaded(self,i):
        self.invalidate()
        self.refresh_preview(i)
        self.refresh_preview(1-i)
        side=self.sides[i]
        self.status.set(f'Список №{i+1}: уникальных {len(side.codes)}, удалено криптохвостов {side.removed}, '
                        f'повторов {side.repeats}, пропущено {side.invalid}.')

    def paste(self,i):
        if self.busy:
            return
        try:
            text=self.clipboard_get()
        except tk.TclError:
            self.status.set('В буфере обмена нет текста.')
            return
        def add():
            self.sides[i].merge(from_text(text))
        self.work(add,lambda _:self._loaded(i),'Читаю буфер обмена…')

    def clear(self,i):
        if self.busy:
            return
        self.sides[i]=Inventory()
        self.invalidate()
        self.refresh_preview(i)
        self.refresh_preview(1-i)
        self.status.set(f'Список №{i+1} очищен.')

    def add_files(self,i):
        if self.busy:
            return
        paths=filedialog.askopenfilenames(parent=self.win,title=f'Список №{i+1}: выбрать Excel / TXT',
                 filetypes=[('Excel и текст','*.xlsx *.xlsm *.xls *.txt')])
        if not paths:
            return
        self.work(lambda:{p:sheet_names(p) for p in paths},
                  lambda selection:self.choose_sheets(i,selection),'Читаю список листов…')

    def choose_sheets(self,i,files):
        options=[(path,s) for path,sheets in files.items() for s in sheets]
        if not options:
            self.status.set('Нет доступных листов.')
            return
        # Single-sheet workbooks and TXT require no additional clicks.
        if all(len(sheets)<=1 for sheets in files.values()):
            self.import_files(i,files)
            return
        dlg=tk.Toplevel(self.win)
        dlg.title('Листы для сравнения')
        dlg.transient(self.win)
        dlg.geometry('580x340')
        dlg.grab_set()
        ttk.Label(dlg,text='Выберите листы Excel. По умолчанию выбраны все.').pack(fill='x',padx=8,pady=6)
        frame=ttk.Frame(dlg)
        frame.pack(fill='both',expand=True,padx=8)
        box=tk.Listbox(frame,selectmode='extended',exportselection=False)
        sb=ttk.Scrollbar(frame,orient='vertical',command=box.yview)
        box.configure(yscrollcommand=sb.set)
        sb.pack(side='right',fill='y')
        box.pack(fill='both',expand=True)
        for path,s in options:
            box.insert('end',f'{Path(path).name} — {s or "TXT"}')
        box.selection_set(0,'end')
        def accept():
            picked={}
            for n in box.curselection():
                path,s=options[n]
                picked.setdefault(path,[]).append(s)
            dlg.destroy()
            if picked:
                self.import_files(i,picked)
        actions=ttk.Frame(dlg)
        actions.pack(fill='x',padx=8,pady=6)
        button(actions,'Выбрать все',command=lambda:box.selection_set(0,'end')).pack(side='left')
        button(actions,'Загрузить',command=accept,style='Green.TButton').pack(side='right')

    def import_files(self,i,selection):
        if self.busy:
            return
        def load():
            self.sides[i].merge(load_files(selection))
        self.work(load,lambda _:self._loaded(i),'Загрузка Excel / TXT…')

    def run(self):
        if self.busy or not all(s.codes for s in self.sides):
            return
        def done(report):
            self.report=report
            for metric,n in zip(self.metrics,(report.common,report.left_only,report.right_only)):
                metric.configure(text=str(n))
            for i in (0,1):
                self.refresh_preview(i)
            self.status.set(f'КИЗ: {report.kiz[0]} совпали / {report.kiz[1]} только УПД / {report.kiz[2]} только факт; '
                            f'КИТУ: {report.kitu[0]} / {report.kitu[1]} / {report.kitu[2]}. '
                            'Дубли учтены отдельно. Вложенность не раскрывается.')
            self.update_controls()
        self.work(lambda:compare(*self.sides),done,'Сравниваю списки…')

    def save(self):
        if self.busy or self.report is None:
            return
        target=filedialog.asksaveasfilename(parent=self.win,defaultextension='.xlsx',
               filetypes=[('Excel','*.xlsx')],initialfile=f'Сравнение КМ {datetime.now():%d.%m.%Y}.xlsx')
        if not target:
            return
        report=self.report
        def save():
            with tempfile.TemporaryDirectory(dir=Path(target).parent) as tmp:
                path=Path(tmp)/'comparison.xlsx'
                export_comparison(report,path)
                os.replace(path,target)
            return target
        self.work(save,lambda path:self.status.set(f'Отчёт сохранён: {path}'),'Формирование Excel…')
