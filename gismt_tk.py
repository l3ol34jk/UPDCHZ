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
    sheet = book.active
    sheet.title = 'КМ и владельцы'
    sheet.append(['КМ', 'GTIN', 'Статус ГИС МТ', 'Статус (код)',
                  'ИНН владельца', 'Владелец', 'КИТУ короба',
                  'Путь от контейнера', 'Статус подтверждён',
                  'Владелец подтверждён', 'Примечание', 'Совпадает с ИНН'])
    for mark in report.marks:
        row = [mark['km'], mark['gtin'], mark['status_ru'], mark['status'],
               mark['owner_inn'], mark['owner_name'], mark['parent_sscc'],
               ' → '.join(mark['path']),
               'Да' if mark['verified'] else 'Нет',
               'Да' if mark['owner_verified'] else 'Нет', mark['note'], mark['matches_inn']]
        sheet.append([''] * len(row))
        idx = sheet._current_row
        for col, value in enumerate(row, start=1):
            _text(sheet.cell(idx, col), value)
    pack = book.create_sheet('Транспортные упаковки')
    pack.append(["КИТУ", 'Уровень', 'Статус', 'ИНН владельца',
                 'Владелец', 'Вложений по ответу', 'Путь'])
    for item in report.packages:
        row = [item['sscc'], item['depth'], item['status_ru'],
               item['owner_inn'], item['owner_name'], item['children_count'],
               ' → '.join(item['path'])]
        pack.append([''] * len(row))
        idx = pack._current_row
        for col, value in enumerate(row, 1):
            _text(pack.cell(idx, col), value)
    issues = book.create_sheet('Предупреждения')
    issues.append(['Результат', 'Комментарий'])
    issues.append(['Источник', 'ГИС МТ True API: только чтение /cises/info'])
    issues.append(['Проверено', getattr(report,'checked_at',None) or datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
    issues.append(['Проверяемый код', ''])
    _text(issues.cell(issues.max_row, 2), report.root_sscc)
    issues.append(['КМ, извлечено', len(report.marks)])
    issues.append(['Контур', environment])
    issues.append(['ИНН для сравнения', inn])
    for warning in report.warnings:
        issues.append(["Требует внимания", ""])
        _text(issues.cell(issues._current_row, 2), warning)
    if not report.warnings:
        issues.append(['Предупреждения', 'Не обнаружены локальным алгоритмом'])
    for ws in book.worksheets:
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
        ws.row_dimensions[1].height = 30
        for cell in ws[1]:
            cell.fill = PatternFill('solid', fgColor='1A3256')
            cell.font = Font(color='FFFFFF', bold=True)
            cell.alignment = Alignment(wrap_text=True)
        for name, width in [('A', 42),('B', 24),('C', 30),('D', 24),
                            ('E', 23),('F', 46),('G', 43),('H', 72),
                            ('I', 20),('J', 24),('K', 46),('L', 24)]:
            ws.column_dimensions[name].width = width
    from gismt_outline import add_outline
    add_outline(book, report, _text, inn)
    book.save(path)


from tkinter.scrolledtext import ScrolledText
from gismt_batch import cells, parse, check_batch
import os
import tempfile


def report_name():
    return datetime.now().strftime('gwirio %d.%m.%Y.xlsx')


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


def result_summary(report, repeats=0, skipped=0):
    from collections import Counter
    def line(label, rows):
        counts = Counter()
        for row in rows:
            status = row.get('status')
            name = {'DISAGGREGATION':'Разагрегировано','DISAGGREGATED':'Разагрегировано',
                    'RETIRED':'Выведено из оборота','INTRODUCED':'В обороте',
                    'IN_CIRCULATION':'В обороте'}.get(status)
            counts[name or (row.get('status_ru') if status else None) or 'Статус не подтверждён'] += 1
        items = ' · '.join(f'{name}: {n}' for name,n in counts.items())
        return f'{label}: {len(rows)}' + (' — '+items if items else '')
    return '\n'.join([line('КИЗ',report.marks),line('Транспортные упаковки',report.packages),
                     f'Повторов: {repeats} · пропущено: {skipped} · предупреждений: {len(report.warnings)}'])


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
    panel = ttk.Frame(parent)
    panel.pack(fill='both', expand=True)
    panel.columnconfigure(1,weight=1)
    panel.rowconfigure(4,weight=1)
    def label(text,row):
        ttk.Label(panel,text=text).grid(row=row,column=0,sticky='w',pady=4,padx=5)
    def full(widget,row):
        widget.grid(row=row,column=0,columnspan=3,sticky='nsew',pady=4)
    full(ttk.Label(panel,text='Проверка КМ · рабочая ГИС МТ · только чтение',
                   font=('Times New Roman',14,'bold')),0)
    label('ИНН',1)
    tax_var = tk.StringVar(value=load_inn())
    inn = ttk.Entry(panel,textvariable=tax_var)
    inn.grid(row=1,column=1,columnspan=2,sticky='ew')
    clipboard(inn)
    saved_label = tk.StringVar(value='ИНН сохранён' if tax_var.get() else '')
    inn.grid_configure(columnspan=1)
    ttk.Label(panel,textvariable=saved_label).grid(row=1,column=2)
    label('УКЭП',2)
    combo = ttk.Combobox(panel,state='readonly',width=46)
    combo.grid(row=2,column=1,sticky='ew')
    full(ttk.Label(panel,text='КИЗ и КИТУ · один код на строку или ячейку Excel'),3)
    from tkinter.font import Font
    panes = tk.PanedWindow(panel, orient='vertical', sashwidth=9, sashrelief='raised',
                           showhandle=True, opaqueresize=True, borderwidth=0)
    full(panes,4)
    upper = ttk.Frame(panes)
    tools = ttk.Frame(upper)
    tools.pack(side='bottom',fill='x',pady=4)
    entry = ScrolledText(upper,height=4,width=78,wrap='none')
    entry.pack(fill='both',expand=True)
    clipboard(entry)
    lower = ttk.Frame(panes)
    rows = load_log_rows()
    log = ScrolledText(lower,height=rows,width=78,wrap='word',state='disabled')
    log.pack(fill='both',expand=True)
    line = Font(root=win,font=log.cget('font')).metrics('linespace')
    margin = max(0,log.winfo_reqheight()-rows*line)
    panes.add(upper,minsize=60,stretch='always')
    panes.add(lower,minsize=2*line+margin,stretch='never')
    status = tk.StringVar()
    full(ttk.Label(panel,textvariable=status,wraplength=790),7)

    def resized(event):
        count = round((lower.winfo_height()-margin)/line)
        try:
            save_log_rows(count)
        except OSError:
            status.set('Не удалось сохранить высоту журнала.')

    panes.bind('<ButtonRelease-1>',lambda event: panes.after_idle(resized, event),add='+')
    actions = ttk.Frame(panel)
    full(actions,8)
    certs, tasks = [], Queue()
    busy = False
    cached = None

    def write(msg):
        log.configure(state='normal')
        log.insert('end',str(msg)+'\n')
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
        paths = paths or filedialog.askopenfilenames(parent=win,title='Добавить коды',
            filetypes=[('Excel и текст','*.xlsx *.xlsm *.xls *.txt'),('Excel','*.xlsx *.xlsm *.xls'),('Блокнот','*.txt')])
        for path in paths:
            try:
                codes, errors, repeats = parse(cells(path, upd_only=upd_only))
                if codes:
                    if upd_only:
                        entry.delete('1.0','end')
                    entry.insert('end', ('\n' if entry.get('1.0','end-1c').strip() else '')+'\n'.join(codes))
                write(f'{Path(path).name}: добавлено {len(codes)}, повторов {repeats}, пропущено {len(errors)}')
                if errors:
                    messagebox.showwarning('Пропущенные значения',
                        f'Пропущено: {len(errors)}. Первые примеры:\n'+'\n'.join(errors[:5]),parent=win)
            except Exception as exc:
                messagebox.showerror('Чтение файла',str(exc),parent=win)

    def invalidate(*args):
        nonlocal cached
        if cached is not None:
            cached = None
            export_button.configure(state='disabled')
            status.set('Данные изменились. Проверьте коды заново.')

    def changed(event):
        if entry.edit_modified():
            entry.edit_modified(False)
            invalidate()

    def set_busy(active):
        nonlocal busy
        busy = active
        state = 'disabled' if active else 'normal'
        for widget in (run,find,inn,entry,*tools.winfo_children()):
            widget.configure(state=state)
        combo.configure(state='disabled' if active else 'readonly')
        export_button.configure(state='normal' if cached is not None and not active else 'disabled')

    def check_worker(auth,codes,errors):
        report = check_batch(TrueApiReader(auth),codes,lambda msg: tasks.put(('progress',msg)))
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
            try:
                while True:
                    kind, value = tasks.get_nowait()
                    if kind=='progress':
                        status.set(value)
                        continue
                    if kind=='error':
                        status.set(failure)
                        write(value)
                    else:
                        success(value)
                    set_busy(False)
                    return
            except Empty:
                win.after(120,poll)
        poll()

    def export_checked():
        if busy or cached is None:
            return
        report, tax = cached
        target = filedialog.asksaveasfilename(parent=win,defaultextension='.xlsx',
            filetypes=[('Excel','*.xlsx')],initialfile=report_name())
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
        if busy:
            return
        try:
            if combo.current()<0:
                raise ValueError('Выберите сертификат УКЭП.')
            remember()
            tax = inn.get().strip()
            auth = AuthSession(tax,certs[combo.current()]['thumbprint'],base_url=PROD)
            codes, errors, repeats = parse([entry.get('1.0','end-1c')])
            if not codes:
                raise ValueError(errors[0] if errors else 'Добавьте КИЗ или транспортные упаковки.')
        except ValueError as exc:
            messagebox.showwarning('Проверка КМ',str(exc),parent=win)
            return
        if errors and not messagebox.askyesno('Проверка КМ',
                '\n'.join(errors[:3])+f'\nПропустить {len(errors)} и проверить {len(codes)}?',parent=win):
            return
        invalidate()
        entry.edit_modified(False)
        status.set(f'Вход в ГИС МТ. Уникальных кодов: {len(codes)}')
        def completed(report):
            nonlocal cached
            cached = (report,tax)
            write(result_summary(report,repeats,len(errors)))
            status.set('Проверка завершена. Можно сформировать отчёт в Excel.')
        execute(lambda: check_worker(auth,codes,errors),completed,
                'Проверка прервана. Подробности в журнале.')

    def load_upd(path):
        if busy:
            status.set('Сначала дождитесь окончания проверки.')
            return
        if entry.get('1.0','end-1c').strip() and not messagebox.askyesno(
                'Коды из УПД','Заменить текущий список кодами из выгрузки?',parent=win):
            return
        add_files([path], upd_only=True)

    find = ttk.Button(panel,text='Найти УКЭП',command=refresh)
    find.grid(row=2,column=2,padx=4)
    for name,cmd in [('Добавить Excel / TXT',add_files),
                     ('Очистить',lambda:entry.delete('1.0','end'))]:
        ttk.Button(tools,text=name,command=cmd).pack(side='left',padx=3)
    run = ttk.Button(actions,text='Проверить коды',command=start)
    run.pack(side='left',padx=3,ipady=4)
    export_button = ttk.Button(actions,text='Сформировать отчёт в Excel',state='disabled',command=export_checked)
    export_button.pack(side='left',padx=3,ipady=4)
    tax_var.trace_add('write',invalidate)
    combo.bind('<<ComboboxSelected>>',invalidate)
    entry.bind('<<Modified>>',changed)
    win.after(150,refresh)
    return load_upd, remember, lambda: busy
