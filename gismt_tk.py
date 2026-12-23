"""Optional Tkinter UI for UPDCHZ: independent read-only GIS MT SSCC checking.

Call open_gismt_window(root) from the current UPDCHZ.pyw window().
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
    issues.append(['Проверено', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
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


def open_gismt_window(parent, upd_path=None):
    win = tk.Toplevel(parent)
    win.title('UPDCHZ 1.5 · Проверка КМ')
    win.transient(parent)
    panel = ttk.Frame(win,padding=14)
    panel.pack(fill='both',expand=True)
    panel.columnconfigure(1,weight=1)
    panel.rowconfigure(4,weight=1)
    def label(text,row):
        ttk.Label(panel,text=text).grid(row=row,column=0,sticky='w',pady=4,padx=5)
    def full(widget,row):
        widget.grid(row=row,column=0,columnspan=3,sticky='nsew',pady=4)
    full(ttk.Label(panel,text='Проверка КМ · рабочая ГИС МТ · только чтение',
                   font=('Times New Roman',14,'bold')),0)
    label('ИНН',1)
    inn = ttk.Entry(panel)
    inn.grid(row=1,column=1,sticky='ew')
    ttk.Button(panel,text='Вставить ИНН',command=clipboard(inn)).grid(row=1,column=2,padx=4)
    label('УКЭП',2)
    combo = ttk.Combobox(panel,state='readonly',width=46)
    combo.grid(row=2,column=1,sticky='ew')
    full(ttk.Label(panel,text='КИЗ и КИТУ · один код на строку или ячейку Excel'),3)
    entry = ScrolledText(panel,height=5,width=82,wrap='none')
    full(entry,4)
    paste = clipboard(entry)
    tools = ttk.Frame(panel)
    full(tools,5)
    log = ScrolledText(panel,height=3,width=82,wrap='word',state='disabled')
    full(log,6)
    status = tk.StringVar()
    full(ttk.Label(panel,textvariable=status,wraplength=790),7)
    actions = ttk.Frame(panel)
    full(actions,8)
    certs, tasks = [], Queue()
    busy = False

    def write(msg):
        log.configure(state='normal')
        log.insert('end',str(msg)+'\n')
        log.see('end')
        log.configure(state='disabled')

    def refresh():
        certs.clear()
        combo.set('')
        combo['values'] = ()
        try:
            certs.extend(list_certificates())
            combo['values'] = [f"…{c['thumbprint'][-8:]} {c['subject']}" for c in certs]
            if certs:
                combo.current(0)
                status.set(f'Сертификатов: {len(certs)}. Выберите УКЭП для входа.')
            else:
                status.set('В личном хранилище Windows нет действующих сертификатов с ключом.')
        except Exception as exc:
            write(exc)
            status.set('Не удалось получить список УКЭП.')

    def add_files(paths=None):
        paths = paths or filedialog.askopenfilenames(parent=win,title='Добавить коды',
            filetypes=[('Excel и текст','*.xlsx *.xlsm *.xls *.txt'),('Excel','*.xlsx *.xlsm *.xls'),('Блокнот','*.txt')])
        for path in paths:
            try:
                codes, errors, repeats = parse(cells(path, upd_only=bool(upd_path and str(path)==str(upd_path))))
                if codes:
                    entry.insert('end', ('\n' if entry.get('1.0','end-1c').strip() else '')+'\n'.join(codes))
                write(f'{Path(path).name}: добавлено {len(codes)}, повторов {repeats}, пропущено {len(errors)}')
                if errors:
                    messagebox.showwarning('Пропущенные значения',
                        f'Пропущено: {len(errors)}. Первые примеры:\n'+'\n'.join(errors[:5]),parent=win)
            except Exception as exc:
                messagebox.showerror('Чтение файла',str(exc),parent=win)

    def start():
        nonlocal busy
        if busy:
            return
        try:
            if combo.current()<0:
                raise ValueError('Выберите сертификат УКЭП.')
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
        target = filedialog.asksaveasfilename(parent=win,defaultextension='.xlsx',
            filetypes=[('Excel','*.xlsx')],initialfile=report_name())
        if not target:
            return
        busy = True
        run.configure(state='disabled')
        status.set(f'Вход в ГИС МТ. Кодов: {len(codes)}, исключено повторов: {repeats}')
        def worker():
            try:
                report = check_batch(TrueApiReader(auth),codes,lambda msg: tasks.put(('progress',msg)))
                report.warnings.extend(errors)
                tasks.put(('progress','Сохраняю Excel…'))
                with tempfile.TemporaryDirectory(dir=Path(target).parent) as tmp:
                    output = Path(tmp)/'result.xlsx'
                    save_result_xlsx(report,output,'Промышленный',tax)
                    os.replace(output,target)
                tasks.put(('done',report))
            except Exception as exc:
                tasks.put(('error',str(exc)))
        threading.Thread(target=worker,daemon=True).start()
        def poll():
            nonlocal busy
            try:
                while True:
                    kind, value = tasks.get_nowait()
                    if kind=='progress':
                        status.set(value)
                        continue
                    busy = False
                    run.configure(state='normal')
                    if kind=='error':
                        status.set('Проверка прервана. Отчёт не сохранён.')
                        write(value)
                    else:
                        status.set(f'КИЗ: {len(value.marks)} · КИТУ: {len(value.packages)} · предупреждений: {len(value.warnings)}')
                        if len(codes)==1:
                            item = (value.packages or value.marks)[0]
                            write(f"{item['status_ru']} · ИНН владельца: {item['owner_inn'] or 'не подтверждён'}")
                        write(target)
                    return
            except Empty:
                win.after(120,poll)
        poll()

    def close():
        if not busy:
            win.destroy()
        else:
            status.set('Дождитесь завершения проверки.')
    win.protocol('WM_DELETE_WINDOW',close)
    ttk.Button(panel,text='Найти УКЭП',command=refresh).grid(row=2,column=2,padx=4)
    for name,cmd in [('Добавить Excel / TXT',add_files),('Вставить коды',paste),
                     ('Очистить',lambda:entry.delete('1.0','end'))]:
        ttk.Button(tools,text=name,command=cmd).pack(side='left',padx=3)
    run = ttk.Button(actions,text='Проверить КМ → Excel',command=start)
    run.pack(side='left',padx=3,ipady=4)
    ttk.Button(actions,text='Закрыть',command=close).pack(side='right')
    refresh()
    if upd_path:
        add_files([upd_path])
    return win
