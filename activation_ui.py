"""The first-launch password prompt; no online requests."""
import tkinter as tk
from tkinter import ttk
from fluent_ui import BASE, INK, MUTED, GREEN, install_fluent, button, skin_caption
from app_identity import _icon, VERSION, AUTHOR


def prompt(activation, ico_text):
    root = tk.Tk()
    root.withdraw()
    try:
        install_fluent(root)
        root.title('UPDCHZ · Первичная активация')
        root.resizable(False, False)
        card = ttk.Frame(root, style='Card.TFrame', padding=22)
        card.pack(fill='both', expand=True, padx=7, pady=7)
        header = ttk.Frame(card)
        header.pack(fill='x', pady=(0, 15))
        logo = _icon(root, ico_text, 48)
        label = ttk.Label(header, image=logo, text='' if logo else '✓')
        label.image = logo
        label.pack(side='left', padx=(0, 12))
        title = ttk.Frame(header)
        title.pack(side='left')
        ttk.Label(title, text=f'UPDCHZ {VERSION}', font=('Segoe UI',18,'bold'), foreground=GREEN).pack(anchor='w')
        ttk.Label(title, text='Первичная активация', foreground=MUTED).pack(anchor='w')
        ttk.Separator(card).pack(fill='x', pady=(0,14))
        ttk.Label(card, text='Добро пожаловать!', font=('Segoe UI',15,'bold')).pack(anchor='w')
        ttk.Label(card, text='Для начала работы введите пароль доступа.').pack(anchor='w', pady=(4,10))
        password = tk.StringVar(master=root)
        entry = ttk.Entry(card, textvariable=password, show='•', width=34)
        entry.pack(fill='x', pady=(0, 7))
        notice = tk.StringVar(master=root, value=' ')
        ttk.Label(card, textvariable=notice, foreground='#B42318', wraplength=320).pack(anchor='w', pady=(0,8))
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
        activate = button(card, 'Активировать программу', command=submit, style='Green.TButton')
        activate.pack(fill='x')
        ttk.Label(card, text=f'Автор: {AUTHOR} · 2026', foreground=MUTED, font=('Segoe UI',9)).pack(pady=(13,0))
        root.bind('<Return>', submit)
        root.bind('<Escape>', lambda _:close())
        root.protocol('WM_DELETE_WINDOW', close)
        root.update_idletasks()
        w,h=root.winfo_reqwidth(),root.winfo_reqheight()
        root.geometry(f'{w}x{h}+{max(0,(root.winfo_screenwidth()-w)//2)}+{max(0,(root.winfo_screenheight()-h)//2)}')
        root.deiconify()
        skin_caption(root)
        entry.focus_set()
        root.mainloop()
        return result
    finally:
        root.destroy()
