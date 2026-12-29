"""Embedded read-only GIS MT panel for UPDCHZ.

Call build_gismt_panel from the main window.
The legacy UПД XML, ZIP, duplication detection and export are not modified.
"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path
from queue import Queue, Empty
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

from gismt_bridge import (
    PROD, list_certificates, AuthSession, TrueApiReader,
)


def _text(cell, value):
    """Keep raw identifiers and names as text, never Excel formulas."""
    cell.value = '' if value is None else str(value).replace(chr(29), '<GS>')
    cell.data_type = 's'
    cell.number_format = '@'


def save_result_xlsx(report, path, environment='', inn=''):
    book = Workbook()
    book.remove(book.active)
    book.properties.subject = getattr(report,'checked_at',None) or datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    from gismt_sources import add_source_sheets
    if getattr(report, 'source_groups', None):
        add_source_sheets(book, report, _text, inn)
    elif getattr(report, 'shipments_enabled', False):
        from gismt_shipment_excel import add_shipments
        add_shipments(book, report, _text)
    else:
        from gismt_outline import add_outline
        add_outline(book, report, _text, inn)
    book.save(path)


from tkinter.scrolledtext import ScrolledText
from gismt_batch import cells, parse, check_batch
import os
import tempfile


def report_name(report=None):
    from report_names import checked_filename, shipment_groups
    source = [g for g in getattr(report, 'source_groups', ()) if g.get('label') != 'Без УПД']
    if source:
        return checked_filename((g.get('number') or g.get('label'), g.get('name'), g.get('inn'))
                                for g in source)
    return checked_filename((s.number, s.buyer, s.inn)
                            for s in shipment_groups(report).values()) if report else checked_filename(())


def clipboard(widget):
    menu = tk.Menu(widget, tearoff=False)
    def paste(event=None):
        try:
            value = widget.clipboard_get()
            if isinstance(widget, tk.Text):
                if widget.tag_ranges('sel'):
                    widget.delete('sel.first', 'sel.last')
                widget.insert('insert', value.replace('\r\n','\n').replace('\r','\n'))
            else:
                if widget.selection_present():
                    widget.delete('sel.first','sel.last')
                widget.insert('insert', value.strip())
        except tk.TclError:
            widget.bell()
        return 'break'

    def key(event):
        if event.keycode == 86 or event.keysym.lower() in ('v','cyrillic_em'):
            return paste()
        action = {65:'SelectAll', 67:'Copy', 88:'Cut'}.get(event.keycode)
        if action:
            widget.event_generate('<<'+action+'>>')
            return 'break'
    widget.bind('<Control-KeyPress>', key)
    widget.bind('<<Paste>>', paste)
    menu.add_command(label='Вставить', command=paste)
    for label, action in [('Копировать','Copy'),('Выделить всё','SelectAll')]:
        menu.add_command(label=label,command=lambda a=action: widget.event_generate('<<'+a+'>>'))
    widget.bind('<Button-3>', lambda e: menu.tk_popup(e.x_root,e.y_root))
    return paste


def inn_path():
    return Path(os.getenv('LOCALAPPDATA') or Path.home()) / 'UPDCHZ' / 'inn.txt'


def _valid_inn(value):
    return value.isascii() and value.isdecimal() and len(value) in (10,12)


def _settings_paths():
    yield inn_path()
    yield Path(os.getenv('USERPROFILE') or Path.home())/'.updchz'/'inn.txt'


def load_inn():
    for path in _settings_paths():
        try:
            value = path.read_text(encoding='utf-8-sig').strip()
            if _valid_inn(value):
                return value
        except (OSError, UnicodeError):
            continue
    return ''


def save_inn(value):
    value = value.strip()
    if value and not _valid_inn(value):
        return False
    saved = False
    for path in _settings_paths():
        try:
            if not value:
                path.unlink(missing_ok=True)
            else:
                path.parent.mkdir(parents=True,exist_ok=True)
                with tempfile.NamedTemporaryFile(dir=path.parent,delete=False) as tmp:
                    tmp.write(value.encode('ascii'))
                try:
                    os.replace(tmp.name,path)
                finally:
                    Path(tmp.name).unlink(missing_ok=True)
            saved = True
            if value and load_inn() == value:
                return True
        except OSError:
            continue
    if not saved or load_inn()!=value:
        raise OSError('Не удалось подтвердить запись ИНН.')
    return True


def summary_parts(report, repeats=0, skipped=0):
    from collections import Counter
    from gismt_outline import tone
    for label, rows in [('КИЗ',report.marks), ('Транспортные упаковки',report.packages)]:
        yield f'{label}: {len(rows)}', ''
        counts = Counter()
        for row in rows:
            status = row.get('status')
            name = {'DISAGGREGATION':'Разагрегировано','DISAGGREGATED':'Разагрегировано',
                    'RETIRED':'Выведено из оборота','INTRODUCED':'В обороте',
                    'IN_CIRCULATION':'В обороте'}.get(status)
            name = name or (row.get('status_ru') if status else None) or 'Статус не подтверждён'
            counts[name, tone(status)] += 1
        for (name, color), count in counts.items():
            yield f'  ● {name}: {count}', color
        yield '\n', ''
    for label, count in [('Повторов',repeats), ('Пропущено',skipped), ('Предупреждений',len(report.warnings))]:
        yield f'● {label}: {count}  ', 'warn' if count else 'ok'


def result_summary(report, repeats=0, skipped=0):
    return ''.join(t for t, tag in summary_parts(report,repeats,skipped))


def log_rows(rows=7):
    return max(2, min(24, rows))


def load_log_rows():
    try:
        return log_rows(int(inn_path().with_name('log_rows.txt').read_text('ascii')))
    except (OSError, ValueError):
        return 7


def save_log_rows(rows):
    path = inn_path().with_name('log_rows.txt')
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = tempfile.NamedTemporaryFile(dir=path.parent, delete=False)
    name = Path(tmp.name)
    try:
        with tmp:
            tmp.write(str(log_rows(rows)).encode('ascii'))
        os.replace(name, path)
    finally:
        name.unlink(missing_ok=True)


def build_gismt_panel(parent):
    win = parent.winfo_toplevel()
    from fluent_ui import (install_fluent, button, Progress, BASE, SURFACE, INK,
                           MUTED, BORDER, ROW, SELECTED, HEADER)
    install_fluent(win)
    panel = ttk.Frame(parent,style='Background.TFrame')
    panel.pack(fill='both', expand=True)
    panel.columnconfigure(1,weight=1)
    panel.rowconfigure(4,weight=1)
    def full(widget,row):
        widget.grid(row=row,column=0,columnspan=3,sticky='nsew',pady=3)
    from tkinter.font import Font
    panes = tk.PanedWindow(panel,orient='vertical',sashwidth=8,sashrelief='flat',
                           showhandle=False,opaqueresize=False,borderwidth=0,background=BASE)
    full(panes,4)
    upper = ttk.Frame(panes,style='Card.TFrame',padding=6)
    compact_style = ttk.Style(win)
    compact_style.configure('CompactTitle.TLabel',font=('Segoe UI',12,'bold'))
    compact_style.configure('Compact.TLabel',font=('Segoe UI',9))
    compact_style.configure('Compact.TCheckbutton',font=('Segoe UI',9),padding=0)
    compact_style.configure('Compact.TEntry',padding=(4,1))
    compact_style.configure('Compact.TCombobox',padding=(4,1))
    compact_style.configure('Compact.TButton',font=('Segoe UI',9),padding=(6,1))
    title = ttk.Label(upper,text='Проверка КМ',style='CompactTitle.TLabel')
    title.pack(fill='x',pady=(0,2))
    fields = ttk.Frame(upper)
    fields.pack(fill='x',pady=(0,2))
    fields.columnconfigure(3,weight=1)
    tax_var = tk.StringVar(master=win,value=load_inn())
    saved_label = tk.StringVar(master=win,value='ИНН сохранён' if tax_var.get() else '')
    ttk.Label(fields,text='ИНН',style='Compact.TLabel').grid(row=0,column=0,padx=4)
    inn = ttk.Entry(fields,textvariable=tax_var,width=13,font=('Segoe UI',10),style='Compact.TEntry')
    inn.grid(row=0,column=1)
    clipboard(inn)
    ttk.Label(fields,text='УКЭП',style='Compact.TLabel').grid(row=0,column=2,padx=6)
    combo = ttk.Combobox(fields,state='readonly',width=20,font=('Segoe UI',10),style='Compact.TCombobox')
    combo.grid(row=0,column=3,sticky='ew')
    lookup = tk.BooleanVar(master=win,value=False)
    cancel_lookup = threading.Event()
    options = ttk.Frame(upper)
    options.pack(fill='x',pady=(0,2))
    shipment_box = ttk.Checkbutton(options, text='Определить УПД отгрузки',
                                   variable=lookup, style='Compact.TCheckbutton', command=lambda: invalidate())
    shipment_box.pack(side='left',padx=4)
    lookup_hint = ttk.Label(options,text='(№, дата, получатель в Excel) · Каждый УПД — отдельный лист Excel',
                            foreground=MUTED,style='Compact.TLabel')
    lookup_hint.pack(side='left',padx=6)
    def stop_search():
        cancel_lookup.set()
        stop_button.configure(state='disabled')
        status.set('Завершаю текущий запрос. Статусы сохранятся.')
    stop_button = button(options,'Остановить поиск УПД',command=stop_search)
    tools = ttk.Frame(upper)
    tools.pack(side='bottom',fill='x',pady=(5,0))
    editor = ttk.Frame(upper,style='Card.TFrame',padding=2)
    editor.pack(fill='both',expand=True)
    numbers = tk.Canvas(editor,width=38,bg=ROW,highlightthickness=0)
    numbers.pack(side='left',fill='y')
    entry = ScrolledText(editor,height=3,width=45,wrap='none',font=('Consolas',11),
                         padx=6,pady=2,undo=True,background='#FFFFFF',
                         foreground=INK,relief='flat',bd=0,highlightthickness=0)
    number_job = None
    line_items = []
    def draw_numbers():
        nonlocal number_job
        number_job = None
        index = entry.index('@0,0')
        n = 0
        while True:
            pos = entry.dlineinfo(index)
            if not pos:
                break
            if n == len(line_items):
                line_items.append(numbers.create_text(33,0,anchor='e',fill=MUTED,font=('Consolas',10)))
            item = line_items[n]
            numbers.coords(item,33,pos[1]+pos[3]/2)
            numbers.itemconfigure(item,text=index.split('.')[0],state='normal')
            n += 1
            index = entry.index(index+' +1line')
            if entry.compare(index,'>=','end'):
                break
        for item in line_items[n:]:
            numbers.itemconfigure(item,state='hidden')
    def schedule_numbers(*args):
        nonlocal number_job
        if args and len(args)==2:
            entry.vbar.set(*args)
        if number_job is None:
            number_job = entry.after(35,draw_numbers)
    def cancel_numbers(event):
        if number_job is not None:
            entry.after_cancel(number_job)
    entry.configure(yscrollcommand=schedule_numbers)
    entry.bind('<Configure>',schedule_numbers)
    entry.bind('<Destroy>',cancel_numbers,add='+')
    entry.pack(fill='both',expand=True)
    clipboard(entry)
    lower_group = ttk.Frame(panes,style='Background.TFrame')
    modes = ttk.Frame(lower_group,style='Background.TFrame')
    modes.pack(fill='x',padx=5,pady=(0,1))
    lower = ttk.Frame(lower_group,style='Card.TFrame',padding=6)
    lower.pack(fill='both',expand=True)
    rows = load_log_rows()
    log = ScrolledText(lower,height=rows,width=78,wrap='word',state='disabled',
                       background='#FFFFFF',foreground=INK,relief='flat',bd=0,highlightthickness=0,
                       font=('Segoe UI',10))
    from status_panel import StatusPanel
    chart = StatusPanel(lower)
    chart.pack(fill='both',expand=True)
    history_panel = ttk.Frame(lower)
    chooser = ttk.Frame(history_panel)
    chooser.pack(fill='x', padx=4, pady=4)
    ttk.Label(chooser,text='КИЗ').pack(side='left',padx=4)
    history_combo = ttk.Combobox(chooser, state='readonly', width=25)
    history_combo.pack(side='left',fill='x',expand=True)
    product_button=ttk.Button(chooser,text='О товаре',style='Compact.TButton')
    from history_status import CurrentStatus
    current_status=CurrentStatus(history_panel)
    current_status.pack(fill='x',padx=4,pady=(0,4))
    from gismt_history_table import HistoryTable
    history_table = HistoryTable(history_panel)
    history_table.pack(fill='both',expand=True,padx=4,pady=(0,3))
    def show_history_message(message):
        product_button.pack_forget()
        history_table.show_message(message)
    show_history_message('Добавьте КИЗ или КИТУ и нажмите «Проверить коды».')
    mode = 'status'
    visible = 'status'
    compact_history=False
    totals = [0]*8
    def paint(event=None):
        chart.set_totals(totals)
    def show_panel(view):
        nonlocal visible,compact_history
        # On short desktops history itself is the priority. The KIZ list and
        # shipment option remain intact and return on the Status/Journal tab.
        compact=view=='history' and win.maxsize()[1]<780
        if compact!=compact_history:
            compact_history=compact
            if compact:
                title.pack_forget()
                editor.pack_forget()
                options.pack_forget()
            else:
                title.pack(before=fields,fill='x',pady=(0,2))
                options.pack(after=fields,fill='x',pady=(0,2))
                editor.pack(fill='both',expand=True)
        if visible != view:
            {'status':chart,'log':log,'history':history_panel}[visible].pack_forget()
            {'status':chart,'log':log,'history':history_panel}[view].pack(fill='both',expand=True)
            visible = view
        limit_sash()
        if view=='history':
            # Leave room for table headings and rows without losing resizable sash.
            def fit_table():
                if visible=='history' and panes.winfo_ismapped():
                    x,y=panes.sash_coord(0)
                    available=panes.winfo_height()
                    up=upper_minimum()
                    lo=min(lower_minimum(),max(1,available-up-int(panes.cget('sashwidth'))))
                    panes.paneconfigure(upper,minsize=up)
                    panes.paneconfigure(lower_group,minsize=lo)
                    panes.sash_place(0,x,max(up,available-lo-35))
            panes.after_idle(fit_table)
        toggle.configure(text='Вернуться' if view == 'log' else 'Журнал')

    def switch_mode(view):
        nonlocal mode
        mode = view
        show_panel(view)
        status_mode.configure(style='Selected.Tab.TButton' if view == 'status' else 'Tab.TButton')
        history_mode.configure(style='Selected.Tab.TButton' if view == 'history' else 'Tab.TButton')
        if view == 'history' and cached is not None:
            fetch_selected_history(reuse=True)

    def toggle_log():
        show_panel(mode if visible == 'log' else 'log')
    toggle=button(tools,'Журнал',command=toggle_log,icon='log')
    toggle.pack(side='right')
    hint=ttk.Label(tools,textvariable=saved_label,foreground=MUTED)
    hint.pack(side='right',padx=6)
    bar=Progress(panel,maximum=100)
    status_mode = button(modes,'Статусы КИЗ / КИТУ',command=lambda:switch_mode('status'),
                         style='Selected.Tab.TButton')
    status_mode.pack(side='left',fill='x',expand=True,padx=(0,3))
    history_mode = button(modes,'История движения КИЗ',command=lambda:switch_mode('history'),
                          style='Tab.TButton')
    history_mode.pack(side='left',fill='x',expand=True,padx=(0,3))
    bar.grid(row=6,column=0,columnspan=3,sticky='ew',pady=(3,1))
    session = None
    def drop_session(*args):
        nonlocal session
        session = None
    tax_var.trace_add('write',drop_session)
    combo.bind('<<ComboboxSelected>>',drop_session)

    line = Font(root=win,font=log.cget('font')).metrics('linespace')
    margin = max(0,log.winfo_reqheight()-rows*line)
    def upper_minimum():
        # Fixed controls, all pack margins, and two visible text lines.
        if compact_history:
            return sum(w.winfo_reqheight() for w in (fields,tools))+25
        return sum(w.winfo_reqheight() for w in (title,fields,options,tools))+(line if visible=='history' else 2*line)+39
    def lower_minimum():
        # Reserve font-aware rows even when the status card is temporarily hidden.
        base = modes.winfo_reqheight()+chart.winfo_reqheight()+15
        if visible=='history':
            base=max(base,modes.winfo_reqheight()+chooser.winfo_reqheight()+
                     current_status.winfo_reqheight()+history_table.header.winfo_reqheight()+max(85,2*(line+16))+
                     history_table.footer.winfo_reqheight()+44)
        return base
    panes.add(upper,minsize=upper_minimum(),stretch='always')
    panes.add(lower_group,minsize=lower_minimum(),height=min(350,max(165,rows*line+margin+35)),stretch='never')
    limit_job = None
    def update_limits():
        nonlocal limit_job
        limit_job=None
        up, lo = upper_minimum(), lower_minimum()
        available=panes.winfo_height()
        sash=int(panes.cget('sashwidth'))
        mapped=panes.winfo_ismapped()
        # A compact history can scroll with one visible row on a small monitor.
        # Keep the fixed fields and action buttons, not an oversized minimum.
        low_effective=lo
        if mapped and visible=='history':
            low_effective=min(lo,max(1,available-up-sash))
        for widget,needed in ((upper,up),(lower_group,low_effective)):
            if int(panes.panecget(widget,'minsize'))!=needed:
                panes.paneconfigure(widget,minsize=needed)
        if mapped:
            overhead=max(0,win.winfo_height()-available)
            width,height=win.minsize()
            _,max_height=win.maxsize()
            # At the work-area limit let the table's scrollbar provide access.
            minimum=min(max_height,overhead+up+lo+sash+4)
            if height!=minimum:
                win.minsize(width,minimum)
            if visible=='history':
                if win.winfo_height()<minimum:
                    win.geometry(f'{win.winfo_width()}x{minimum}')
                if available>=up+sash and lower_group.winfo_height()<low_effective:
                    x,_=panes.sash_coord(0)
                    panes.sash_place(0,x,max(up,available-low_effective-sash))
            elif upper.winfo_height()<up and available>=up+sash:
                # Restore the editor's viewport when leaving compact history.
                x,_=panes.sash_coord(0)
                panes.sash_place(0,x,up)
    def limit_sash(event=None):
        nonlocal limit_job
        if limit_job is None:
            limit_job=panes.after(50,update_limits)
    for fixed in (title,fields,options,tools,modes,chart,panes,current_status):
        fixed.bind('<Configure>',limit_sash,add='+')
    def cancel_limits(event):
        if limit_job is not None:
            panes.after_cancel(limit_job)
    panes.bind('<Destroy>',cancel_limits,add='+')
    panes.after_idle(limit_sash)
    status = tk.StringVar(master=win)
    status_label=ttk.Label(panel,textvariable=status,wraplength=600,style='Background.TLabel')
    full(status_label,7)
    def wrap_status(event):
        width=max(200,event.width-12)
        if str(status_label.cget('wraplength'))!=str(width):
            status_label.configure(wraplength=width)
    panel.bind('<Configure>',wrap_status,add='+')

    def resized(event):
        count = round((lower.winfo_height()-margin)/line)
        try:
            save_log_rows(count)
        except OSError:
            status.set('Не удалось сохранить высоту журнала.')

    panes.bind('<ButtonRelease-1>',lambda event: panes.after_idle(resized, event) if panes.identify(event.x,event.y) else None,add='+')
    actions = ttk.Frame(panel,style='Background.TFrame')
    full(actions,8)
    certs, tasks = [], Queue()
    busy = False
    cached = None
    history_marks = {}
    sources = []
    imported_crypto = 0

    for tag, color in [('ok','#10743C'),('warn','#986000'),('bad','#B42318')]:
        log.tag_configure(tag,foreground=color)
    log.tag_configure('warn',background='#FFF3BE')

    def write(msg, tag='bad'):

        if not isinstance(msg,list) and tag in ('bad','warn') and not cached and visible == 'status':
            toggle_log()
        log.configure(state='normal')
        if isinstance(msg,list):
            for part, style in msg:
                log.insert('end',part,(style,) if style else ())
        else:
            log.insert('end','● '+str(msg),(tag,))
        log.insert('end','\n',())
        log.see('end')
        log.configure(state='disabled')

    def remember(*args):
        try:
            value = tax_var.get().strip()
            if args and not _valid_inn(value):
                saved_label.set('')
                return
            ok = save_inn(value)
            saved_label.set('ИНН сохранён' if ok and value else '')
        except OSError:
            saved_label.set('Ошибка записи')
            write('Не удалось сохранить ИНН в профиле Windows.')
    tax_var.trace_add('write',remember)
    inn.bind('<FocusOut>',lambda event: remember())

    def refresh():
        if busy or find.instate(['disabled']):
            return
        invalidate()
        find.configure(state='disabled')
        drop_session()
        certs.clear()
        combo.set('')
        combo['values'] = ()
        status.set('Поиск сертификатов Windows…')
        answers = Queue()

        def scan():
            try:
                answers.put(list_certificates())
            except Exception as exc:
                answers.put(exc)

        def finish():
            try:
                result = answers.get_nowait()
            except Empty:
                win.after(100, finish)
                return
            find.configure(state='normal')
            if isinstance(result, Exception):
                write(result)
                status.set('Не удалось получить список УКЭП.')
                return
            certs.extend(result)
            combo['values'] = [f"…{c['thumbprint'][-8:]} {c['subject']}" for c in certs]
            if certs:
                combo.current(0)
                status.set(f'Сертификатов: {len(certs)}. Выберите УКЭП для входа.')
            else:
                status.set('В личном хранилище Windows нет действующих сертификатов с ключом.')

        threading.Thread(target=scan, daemon=True).start()
        finish()

    def add_files(paths=None, upd_only=False):
        if busy:
            return
        paths = paths or filedialog.askopenfilenames(parent=win,title='Добавить коды',
            filetypes=[('Excel и текст','*.xlsx *.xlsm *.xls *.txt'),('Excel','*.xlsx *.xlsm *.xls'),('Блокнот','*.txt')])
        if not paths:
            return
        def read_files():
            from gismt_sources import read_sources
            results=[]
            for path in paths:
                try:
                    stats = {}
                    codes, errors, repeats = parse(cells(path, upd_only=upd_only),stats)
                    imported = read_sources(path) if codes else []
                    results.append((Path(path).name, codes, errors, repeats, imported, None, stats['removed'], '\n'.join(codes)))
                except Exception as exc:
                    results.append((Path(path).name, [], [], 0, [], str(exc), 0, ''))
            return results
        def loaded(results):
            nonlocal imported_crypto
            # Controls stay disabled during I/O; only Tk's main thread inserts data.
            entry.configure(state='normal')
            for name,codes,errors,repeats,imported,error,removed,joined in results:
                if error:
                    messagebox.showerror('Чтение файла',error,parent=win)
                    continue
                if codes:
                    if upd_only:
                        sources.clear()
                        imported_crypto = 0
                        entry.delete('1.0','end')
                    existing = {g.get('source_id'):g for g in sources}
                    for group in imported:
                        previous = existing.get(group.get('source_id'))
                        if previous is not None:
                            previous['codes'].update(group['codes'])
                        else:
                            sources.append(group)
                    entry.insert('end', ('\n' if entry.index('end-1c')!='1.0' else '')+joined)
                    imported_crypto += removed
                    invalidate()
                write(f'{name}: добавлено {len(codes)}, повторов {repeats}, удалено криптохвостов {removed}, пропущено {len(errors)}', 'warn' if errors or repeats else 'ok')
                if errors:
                    messagebox.showwarning('Пропущенные значения',
                        f'Пропущено: {len(errors)}. Первые примеры:\n'+'\n'.join(errors[:5]),parent=win)
            status.set('Коды загружены. Нажмите «Проверить коды».')
        status.set('Загрузка кодов из файлов…')
        execute(read_files,loaded,'Не удалось загрузить коды.')
    def invalidate(*args):
        nonlocal cached, displayed_history
        displayed_history=None
        if cached is not None:
            cached = None
            history_marks.clear()
            current_status.set_mark(None)
            history_combo.set('')
            history_combo['values'] = ()
            show_history_message('Данные изменились. Проверьте коды заново.')
            totals[:] = [0]*8
            paint()
            bar.configure(value=0)
            export_button.configure(state='disabled')
            status.set('Данные изменились. Проверьте коды заново.')

    def changed(event):
        if entry.edit_modified():
            entry.edit_modified(False)
            invalidate()
            # Reconcile source membership once, on a background worker at check
            # time; never parse the entire list on each edit or scroll.
            schedule_numbers()
    def set_busy(active):
        nonlocal busy
        busy = active
        if not active:
            stop_button.pack_forget()
            lookup_hint.pack(side='left',padx=6)
        state = 'disabled' if active else 'normal'
        for widget in (run,find,inn,entry,shipment_box,status_mode,history_mode,*[w for w in tools.winfo_children() if isinstance(w,ttk.Button)]):
            widget.configure(state=state)
        combo.configure(state='disabled' if active else 'readonly')
        history_combo.configure(state='disabled' if active else 'readonly')
        export_button.configure(state='normal' if cached is not None and not active else 'disabled')

    def check_worker(auth,codes,errors,search,source_snapshot):
        try:
            auth.token()
            reader = TrueApiReader(auth)
            def progress(msg):
                tasks.put(('progress',msg))
            report = check_batch(reader,codes,progress,sources=source_snapshot)
            if search:
                from gismt_shipments import lookup_shipments
                tasks.put(('shipments',None))
                progress('0%  ·  Поиск исходящих УПД…')
                lookup_shipments(reader,report,progress,cancel_lookup.is_set)
        finally:
            auth.http.close()
        report.warnings.extend(errors)
        report.checked_at = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        return report

    def execute(operation, success, failure):
        set_busy(True)
        def worker():
            try:
                tasks.put(('done',operation()))
            except Exception as exc:
                tasks.put(('error',str(exc)))
        threading.Thread(target=worker,daemon=True).start()
        def poll():
            latest = None
            def apply_progress(value):
                if value is not None:
                    status.set(value)
                    if '%' in value:
                        bar.configure(value=int(value.split('%')[0]))
            try:
                while True:
                    kind, value = tasks.get_nowait()
                    if kind=='shipments':
                        lookup_hint.pack_forget()
                        stop_button.configure(state='normal')
                        stop_button.pack(side='right')
                        continue
                    if kind=='progress':
                        latest=value
                        continue
                    apply_progress(latest)
                    if kind=='error':
                        status.set(failure)
                        write(value)
                    else:
                        if success(value) is True:
                            return
                    set_busy(False)
                    return
            except Empty:
                apply_progress(latest)
                win.after(120,poll)
        poll()

    def inspect_package(package):
        if busy or session is None or cached is None:
            return
        auth=session
        def read_children():
            try:
                state=TrueApiReader(auth).read([package])[package]
                return state.children
            finally:
                auth.http.close()
        def display(children):
            status.set('Запрос состава завершён.')
            if children is None:
                messagebox.showinfo('КИТУ','ГИС МТ не подтвердила состав упаковки.',parent=win)
                return
            from tkinter.scrolledtext import ScrolledText
            dialog=tk.Toplevel(win)
            dialog.title('Текущий состав КИТУ')
            dialog.transient(win)
            ttk.Label(dialog,text=package+'  ·  Прямых вложений: '+str(len(children))).pack(anchor='w',padx=10,pady=6)
            ttk.Label(dialog,text='На момент запроса. Исторический состав мог отличаться.').pack(anchor='w',padx=10)
            box=ScrolledText(dialog,width=60,height=16,wrap='none')
            box.pack(fill='both',expand=True,padx=10,pady=8)
            offset=0
            def page(start):
                nonlocal offset
                offset=max(0,min(start,((max(1,len(children))-1)//250)*250))
                box.configure(state='normal')
                box.delete('1.0','end')
                box.insert('1.0','\n'.join(children[offset:offset+250]) or 'Вложений нет')
                box.configure(state='disabled')
                info.configure(text=f'{offset+1 if children else 0}–{min(offset+250,len(children))} из {len(children)}')
            info=ttk.Label(dialog)
            info.pack(side='left',padx=10)
            ttk.Button(dialog,text='Назад',command=lambda:page(offset-250)).pack(side='left')
            ttk.Button(dialog,text='Далее',command=lambda:page(offset+250)).pack(side='left')
            dialog.bind('<Escape>',lambda e:dialog.destroy())
            page(0)
        status.set('Запрашиваю текущий состав КИТУ…')
        execute(read_children,display,'Не удалось получить состав КИТУ.')
    history_table.open_package=inspect_package
    displayed_history = None
    def fetch_selected_history(event=None, *, reuse=False):
        nonlocal displayed_history
        if busy or cached is None or session is None:
            return
        report, _ = cached
        code = history_combo.get()
        if reuse and displayed_history == (id(report),code):
            return
        if not code:
            current_status.set_mark(None)
            show_history_message('В проверке нет КИЗ. История КИТУ здесь не отображается.')
            return
        from gismt_history import load_history_view, history_notice
        mark=history_marks.get(code)
        current_status.set_mark(mark,getattr(report,'checked_at',''))
        from gismt_bridge import RequestError
        auth = session

        def operation():
            try:
                return load_history_view(TrueApiReader(auth), report, code), ''
            except RequestError as exc:
                return [], 'Нет доступа к истории данного КИЗ.' if exc.status == 403 else f'История недоступна (HTTP {exc.status}).'
            except (ValueError, KeyError, TypeError):
                return [], 'Получен некорректный ответ истории ГИС МТ.'
            except Exception:
                return [], 'Не удалось получить историю. Повторите проверку позже.'
            finally:
                auth.http.close()

        def completed(value):
            nonlocal displayed_history
            rows, error = value
            displayed_history=(id(report),code) if not error and not getattr(report,'packing_warning','') else None
            if error or not rows:
                history_table.show_message(error or 'Доступных событий нет. Это не означает, что движения не было.')
            else:
                history_table.show_rows(rows)
                if rows[0].product:
                    product_button.configure(command=lambda:messagebox.showinfo('Карточка товара',rows[0].product,parent=win))
                    product_button.pack(side='right',padx=3)
            current_status.set_notice('История недоступна для сопоставления.' if error else
                                      ' '.join(filter(None,(history_notice(mark.get('status') if mark else None,rows),getattr(report,'packing_warning','')))))
            history_panel.after_idle(lambda: show_panel('history') if visible=='history' else limit_sash())
            bar.configure(value=100)
            status.set(error or f'Доступных событий: {len(rows)}. Статусы и Excel сохранены.')
        show_history_message('Запрашиваю доступную историю КИЗ…')
        status.set('История движения КИЗ…')
        execute(operation,completed,'Не удалось получить историю КИЗ.')

    history_combo.bind('<<ComboboxSelected>>',fetch_selected_history)

    def export_checked():
        if busy or cached is None:
            return
        report, tax = cached
        target = filedialog.asksaveasfilename(parent=win,defaultextension='.xlsx',
            filetypes=[('Excel','*.xlsx')],initialfile=report_name(report))
        if not target:
            return
        def save():
            with tempfile.TemporaryDirectory(dir=Path(target).parent) as tmp:
                output = Path(tmp)/'result.xlsx'
                save_result_xlsx(report,output,'Промышленный',tax)
                os.replace(output,target)
            return target
        status.set('Сохраняю проверенные данные…')
        execute(save,lambda path: status.set(f'Отчёт сохранён: {path}'),
                'Не удалось сохранить Excel. Выберите другой файл и повторите сохранение.')

    def start():
        nonlocal session
        if busy:
            return
        if mode == 'history' and cached is not None:
            show_panel('history')
            fetch_selected_history()
            return
        try:
            if combo.current()<0:
                raise ValueError('Выберите сертификат УКЭП.')
            remember()
            tax = inn.get().strip()
            thumb = certs[combo.current()]['thumbprint']
            if session is None or (session.inn,session.thumbprint)!=(tax,thumb):
                session = AuthSession(tax,thumb,base_url=PROD)
            auth = session
        except ValueError as exc:
            messagebox.showwarning('Проверка КМ',str(exc),parent=win)
            return
        raw_text = entry.get('1.0','end-1c')
        search = lookup.get()
        status.set('Подготовка кодов к проверке…')
        def prepare():
            from gismt_sources import active_sources
            stats = {}
            codes, errors, repeats = parse([raw_text],stats)
            return codes, errors, repeats, active_sources(sources,codes), stats
        # Chain the network phase after validation/confirmation without making
        # the controls editable between the two background operations.
        execute(prepare,lambda data: checked_input(data,auth,tax,search),
                'Не удалось подготовить коды.')

    def checked_input(data,auth,tax,search):
        codes, errors, repeats, source_snapshot, stats = data
        if not codes:
            messagebox.showwarning('Проверка КМ',errors[0] if errors else 'Добавьте КИЗ или транспортные упаковки.',parent=win)
            return
        if errors and not messagebox.askyesno('Проверка КМ',
                '\n'.join(errors[:3])+f'\nПропустить {len(errors)} и проверить {len(codes)}?',parent=win):
            return
        sources[:] = source_snapshot
        invalidate()
        entry.edit_modified(False)
        bar.configure(value=0)
        log.configure(state='normal')
        log.delete('1.0','end')
        log.configure(state='disabled')
        status.set(f'Вход в ГИС МТ. Уникальных кодов: {len(codes)}')
        cancel_lookup.clear()
        def completed(report):
            nonlocal cached
            cached = (report,tax)
            write(list(summary_parts(report,repeats,len(errors))))
            write(f'Загружено: {stats["loaded"]}. Удалено криптохвостов перед проверкой: {stats["removed"]}. '
                  f'При добавлении файлов с момента очистки: {imported_crypto}. Готово к проверке: {len(codes)}.', 'ok')
            from gismt_outline import tone
            from collections import Counter
            counts=Counter(tone(m['status']) for m in report.marks)
            packing=Counter(tone(p['status']) for p in report.packages)
            totals[:] = [len(report.marks),len(report.packages),counts['ok'],counts['warn'],counts['bad'],packing['ok'],packing['warn'],packing['bad']]
            history_marks.clear()
            history_marks.update((m['km'],m) for m in report.marks)
            history_combo['values'] = list(history_marks)
            if report.marks:
                history_combo.current(0)
                current_status.set_mark(report.marks[0],getattr(report,'checked_at',''))
            else:
                history_combo.set('')
                current_status.set_mark(None)
            show_history_message('Выберите КИЗ для просмотра истории.' if report.marks else 'В проверке нет КИЗ.')
            show_panel(mode)
            paint()
            bar.configure(value=100)
            seconds=max(report.elapsed,.001)
            status.set(f'100%  ·  {report.count} кодов за {seconds:.1f} с  ·  {report.count/seconds:.0f} код/с  ·  Предупреждений: {len(report.warnings)}')
            if search:
                detail = f'КИЗ с УПД: {report.shipment_count} из {len(report.marks)}'
                status.set(f'{detail}  ·  {seconds:.1f} с  ·  Предупреждений: {len(report.warnings)}')
                write(detail, 'ok' if report.shipment_count else 'warn')
            for warning in report.warnings[:30]:
                write(warning,'warn')
            if len(report.warnings)>30:
                write('Показаны первые 30 предупреждений.','warn')
            if mode == 'history':
                win.after_idle(fetch_selected_history)
        execute(lambda: check_worker(auth,codes,errors,search,source_snapshot),completed,
                'Проверка прервана. Подробности в журнале.')
        return True

    def load_upd(path):
        if busy:
            status.set('Сначала дождитесь окончания проверки.')
            return
        if entry.get('1.0','end-1c').strip() and not messagebox.askyesno(
                'Коды из УПД','Заменить текущий список кодами из выгрузки?',parent=win):
            return
        add_files([path], upd_only=True)

    find = button(fields,'Найти УКЭП',command=refresh,icon='search',style='Compact.TButton')
    find.grid(row=0,column=4,padx=4)
    def clear_codes():
        nonlocal imported_crypto
        imported_crypto = 0
        sources.clear()
        entry.delete('1.0','end')
        invalidate()
    button(tools,'Добавить Excel / TXT',command=add_files,style='SoftGreen.TButton',
           icon='excel').pack(side='left',padx=3)
    button(tools,'Очистить',command=clear_codes,icon='clear').pack(side='left',padx=3)
    run = button(actions,'Проверить коды',style='Green.TButton',command=start,icon='play')
    run.pack(side='left',padx=3,ipady=2,fill='x',expand=True)
    export_button = button(actions,'Сохранить в Excel',state='disabled',command=export_checked,icon='excel')
    export_button.pack(side='left',padx=3,ipady=2,fill='x',expand=True)
    tax_var.trace_add('write',invalidate)
    combo.bind('<<ComboboxSelected>>',invalidate,add='+')
    entry.bind('<<Modified>>',changed)
    win.after(150,refresh)
    def shutdown():
        remember()
        drop_session()
    return load_upd, shutdown, lambda: busy
