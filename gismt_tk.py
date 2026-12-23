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
    PROD, SANDBOX, clean_code, list_certificates, AuthSession, TrueApiReader,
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
                  'ИНН владельца', 'Владелец', 'SSCC короба',
                  'Путь от контейнера', 'Статус подтверждён',
                  'Владелец подтверждён', 'Примечание', 'Совпадает с ИНН'])
    for mark in report.marks:
        row = [mark['km'], mark['gtin'], mark['status_ru'], mark['status'],
               mark['owner_inn'], mark['owner_name'], mark['parent_sscc'],
               ' → '.join(mark['path']),
               'Да' if mark['verified'] else 'Нет',
               'Да' if mark['owner_verified'] else 'Нет', mark['note'], mark['matches_inn']]
        sheet.append([''] * len(row))
        idx = sheet.max_row
        for col, value in enumerate(row, start=1):
            _text(sheet.cell(idx, col), value)
    pack = book.create_sheet('Упаковки SSCC')
    pack.append(['SSCC', 'Уровень', 'Статус', 'ИНН владельца',
                 'Владелец', 'Вложений по ответу', 'Путь'])
    for item in report.packages:
        row = [item['sscc'], item['depth'], item['status_ru'],
               item['owner_inn'], item['owner_name'], item['children_count'],
               ' → '.join(item['path'])]
        pack.append([''] * len(row))
        idx = pack.max_row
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
        issues.append(['Требует внимания', warning])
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
    book.save(path)


def open_gismt_window(parent):
    window = tk.Toplevel(parent)
    window.title('UPDCHZ — Проверка КМ · ГИС МТ (только чтение)')
    window.geometry('900x495')
    window.minsize(630, 405)
    window.transient(parent)
    outer = ttk.Frame(window, padding=16)
    outer.pack(fill='both', expand=True)
    ttk.Label(outer, text='Проверка КМ · КИЗ или транспортная упаковка',
              font=('Times New Roman', 14, 'bold')).pack(anchor='w', pady=(0, 8))
    ttk.Label(outer, text=('Операция только читает статусы и владельцев через True API. '
                           'Никакой разагрегации, отправки документов и изменений в ГИС МТ.'),
              wraplength=800).pack(anchor='w', fill='x', pady=(0, 10))
    form = ttk.Frame(outer)
    form.pack(fill='x')
    inn = tk.StringVar()
    sscc = tk.StringVar()
    environment = tk.StringVar(value='Тестовый')
    certificate = tk.StringVar()
    status = tk.StringVar(value='Выберите сертификат и введите данные.')
    certs = []
    ttk.Label(form, text='Контур:').grid(row=0,column=0,sticky='w',padx=4,pady=4)
    ttk.Combobox(form,values=('Промышленный','Тестовый'),state='readonly',
                 textvariable=environment,width=20).grid(row=0,column=1,sticky='w')
    ttk.Label(form,text='ИНН:').grid(row=0,column=2,sticky='e',padx=8)
    ttk.Entry(form,textvariable=inn,width=24).grid(row=0,column=3,sticky='we')
    ttk.Label(form,text='УКЭП:').grid(row=1,column=0,sticky='w',padx=4,pady=4)
    cert_combo = ttk.Combobox(form,textvariable=certificate,state='readonly',width=43)
    cert_combo.grid(row=1,column=1,columnspan=3,sticky='we')
    ttk.Label(form,text='КИЗ / КИТУ:').grid(row=2,column=0,sticky='w',padx=4,pady=4)
    ttk.Entry(form,textvariable=sscc,width=59).grid(row=2,column=1,columnspan=3,sticky='we')
    form.columnconfigure(3, weight=1)
    output = tk.Text(outer,height=9,wrap='word',state='disabled')
    output.pack(fill='both',expand=True,pady=(10,5))
    ttk.Label(outer,textvariable=status,wraplength=800).pack(fill='x',pady=4)

    def write(text):
        output.configure(state='normal')
        output.insert('end',str(text)+'\n')
        output.see('end')
        output.configure(state='disabled')

    def refresh():
        nonlocal certs
        certs = []
        cert_combo.set('')
        try:
            certs = list_certificates()
            cert_combo['values'] = [f'…{c["thumbprint"][-8:]} {c["subject"]}' for c in certs]
            if certs:
                cert_combo.current(0)
                status.set(f'Найдено сертификатов: {len(certs)}. Выберите УКЭП для входа.')
            else:
                status.set('Нет действующих сертификатов с ключом в Windows → Личное. Проверьте подключение токена.')
        except Exception as exc:
            status.set('Не удалось получить список УКЭП. Подробности выше.')
            write(str(exc))

    tasks = Queue()
    in_progress = {'flag':False}
    def run():
        if in_progress['flag']:
            return
        ix = cert_combo.current()
        if ix < 0 or ix >= len(certs):
            messagebox.showwarning('УКЭП','Выберите сертификат с доступным закрытым ключом.',parent=window)
            return
        try:
            AuthSession(inn.get().strip(), certs[ix]['thumbprint'], base_url=SANDBOX)
            clean_code(sscc.get())
        except ValueError as exc:
            messagebox.showwarning('Проверка КМ',str(exc),parent=window)
            return
        target = filedialog.asksaveasfilename(parent=window,defaultextension='.xlsx',
                                              filetypes=[('Excel','*.xlsx')],
                                              initialfile='UPDCHZ_GISMT_KM.xlsx')
        if not target:
            return
        if Path(target).exists() and not messagebox.askyesno('Заменить файл?',
                          f'Перезаписать {Path(target).name}?',parent=window):
            return
        data = (inn.get().strip(),certs[ix]['thumbprint'],
                sscc.get().strip(),environment.get(),target)
        in_progress['flag'] = True
        run_button.configure(state='disabled')
        status.set('Проверка ГИС МТ выполняется, запись документов не производится.')

        def worker():
            try:
                corp_inn, thumb, code, env, xlsx = data
                base = PROD if env == 'Промышленный' else SANDBOX
                auth = AuthSession(corp_inn, thumb, base_url=base)
                report = TrueApiReader(auth).check_code(code)
                save_result_xlsx(report, xlsx, env, corp_inn)
                root = (report.packages or report.marks)[0]
                summary = ('КИТУ' if report.packages else 'КИЗ') + ': ' + root['status_ru']
                summary += ' · ИНН владельца: ' + str(root['owner_inn'] or 'не подтверждён')
                tasks.put(('ok', xlsx, summary, len(report.marks), len(report.packages),
                           list(report.warnings)))
            except Exception as exc:
                tasks.put(('error', type(exc).__name__, str(exc)))
        threading.Thread(target=worker,daemon=True,name='UPDCHZ-GISMT-readonly').start()

    def poll():
        if not window.winfo_exists():
            return
        try:
            while True:
                result = tasks.get_nowait()
                in_progress['flag'] = False
                run_button.configure(state='normal')
                if result[0] == 'ok':
                    _, target, summary, marks, packages, warnings = result
                    write(summary)
                    status.set(f'Проверено {marks} КМ, {packages} упаковок; предупреждений: {len(warnings)}')
                    write(f'Отчёт: {target}')
                    for issue in warnings[:12]:
                        write('⚠ ' + issue)
                else:
                    status.set('Проверка завершилась ошибкой; сведения не изменены.')
                    write(result[1] + ': ' + result[2][:450])
        except Empty:
            pass
        window.after(150,poll)

    buttons = ttk.Frame(outer)
    buttons.pack(anchor='w',pady=5)
    ttk.Button(buttons,text='Найти УКЭП',command=refresh).pack(side='left',padx=5)
    run_button = ttk.Button(buttons,text='Проверить КМ → Excel',command=run)
    run_button.pack(side='left',padx=5)
    ttk.Button(buttons,text='Закрыть',command=window.destroy).pack(side='left',padx=5)
    window.after(150,poll)
    refresh()
    return window
