"""The first-launch password prompt; no online requests."""
import tkinter as tk
from tkinter import ttk
from fluent_ui import BASE, INK, MUTED, GREEN, install_fluent, button, skin_caption
from app_identity import _icon, _dialog_font, _dialog_scale, _dialog_styles, VERSION, AUTHOR


def prompt(activation, ico_text):
    root = tk.Tk()
    root.withdraw()
    try:
        install_fluent(root)
        _dialog_styles(root)
        root.title('UPDCHZ · Первичная активация')
        root.resizable(False, False)
        card = ttk.Frame(root, style='Card.TFrame', padding=22)
        card.pack(fill='both', expand=True, padx=7, pady=7)
        header = tk.Frame(card,background='#102E4D',padx=12,pady=9)
        header.pack(fill='x', pady=(0, 15))
        logo = _icon(root, ico_text, round(48*_dialog_scale(root)))
        if logo is not None:
            root.iconphoto(True,logo)
        label = tk.Label(header, image=logo, text='' if logo else '✓',
                         background='#102E4D',foreground='#FFDC24')
        label.image = logo
        label.pack(side='left', padx=(0, 12))
        title = tk.Frame(header,background='#102E4D')
        title.pack(side='left')
        tk.Label(title, text=f'UPDCHZ {VERSION}', font=_dialog_font(root,24,'bold'),
                 foreground='#FFFFFF',background='#102E4D').pack(anchor='w')
        tk.Label(title, text='Первичная активация', font=_dialog_font(root,14),
                 foreground='#D5E7F7',background='#102E4D').pack(anchor='w')
        ttk.Separator(card).pack(fill='x', pady=(0,14))
        ttk.Label(card, text='Добро пожаловать!', font=_dialog_font(root,20,'bold')).pack(anchor='w')
        ttk.Label(card, text='Для начала работы введите пароль доступа.',font=_dialog_font(root,14)).pack(anchor='w', pady=(4,10))
        password = tk.StringVar(master=root)
        entry = ttk.Entry(card, textvariable=password, show='•', width=34, font=_dialog_font(root,16),style='Dialog.TEntry')
        entry.pack(fill='x', pady=(0, 7))
        notice = tk.StringVar(master=root, value=' ')
        ttk.Label(card, textvariable=notice, foreground='#B42318', font=_dialog_font(root,13),wraplength=320).pack(anchor='w', pady=(0,8))
        result = False
        pending = None
        def close():
            nonlocal pending
            if pending is not None:
                root.after_cancel(pending)
                pending = None
            password.set('')
            root.quit()
        def verify():
            nonlocal result, pending
            pending = None
            value = password.get()
            password.set('')
            try:
                result = activation.activate(value)
            except Exception:
                notice.set('Не удалось сохранить активацию. Проверьте права Windows.')
            else:
                notice.set(' ' if result else 'Неверный пароль. Попробуйте ещё раз.')
            if result:
                close()
            else:
                entry.state(['!disabled'])
                activate.state(['!disabled'])
                entry.focus_set()
        def submit(event=None):
            nonlocal pending
            if pending is None:
                if not password.get():
                    notice.set('Введите пароль доступа.')
                    return
                entry.state(['disabled'])
                activate.state(['disabled'])
                notice.set('Проверка…')
                pending = root.after(30, verify)
        activate = button(card, 'Активировать программу', command=submit, style='ActivatePrimary.Green.TButton')
        activate.pack(fill='x')
        ttk.Label(card, text=f'Автор: {AUTHOR} · 2026', foreground=MUTED, font=_dialog_font(root,12)).pack(pady=(13,0))
        root.bind('<Return>', submit)
        root.bind('<Escape>', lambda _:close())
        root.protocol('WM_DELETE_WINDOW', close)
        root.update_idletasks()
        w,h=root.winfo_reqwidth(),root.winfo_reqheight()
        root.geometry(f'{w}x{h}+{max(0,(root.winfo_screenwidth()-w)//2)}+{max(0,(root.winfo_screenheight()-h)//2)}')
        root.deiconify()
        root.update_idletasks()
        skin_caption(root)
        entry.focus_set()
        root.mainloop()
        return result
    finally:
        root.destroy()
