"""Local, non-modal launch notification and the public project contact card."""
import base64
import struct
import time
import tkinter as tk
from tkinter import ttk
from fluent_ui import BASE, SURFACE, INK, MUTED, BORDER, GREEN, button, skin_caption

VERSION = '2.7'
AUTHOR = 'Потапов Владимир'
EMAIL = 'potapovtlt@yandex.ru'
TELEGRAM = '+7 916 215-04-43'
GITHUB = 'https://github.com/l3ol34jk/UPDCHZ'
CREDIT = 'Изготовлено Потаповым Владимиром'


def _scale(window):
    return max(1.0, min(2.5, float(window.tk.call('tk', 'scaling')) / (96/72)))


def _icon(window, ico_text, target):
    """Reuse the actual embedded yellow icon; no new dependencies or files."""
    try:
        data=base64.b64decode(ico_text)
        count=struct.unpack_from('<H',data,4)[0]
        pngs=[]
        for i in range(count):
            w,h,_,_,_,_,size,offset=struct.unpack_from('<BBBBHHII',data,6+i*16)
            raw=data[offset:offset+size]
            if raw.startswith(b'\x89PNG\r\n\x1a\n'):
                pngs.append((w or 256,raw))
        if not pngs:
            return None
        width,raw=max(pngs,key=lambda v:v[0])
        im=tk.PhotoImage(master=window,data=base64.b64encode(raw).decode('ascii'),format='png')
        return im.subsample(max(1,round(width/target)))
    except (ValueError,TypeError,struct.error,tk.TclError):
        return None


def _center(window,root):
    window.update_idletasks()
    w,h=window.winfo_reqwidth(),window.winfo_reqheight()
    x=root.winfo_rootx()+(root.winfo_width()-w)//2
    y=root.winfo_rooty()+(root.winfo_height()-h)//2
    x=max(0,min(x,root.winfo_screenwidth()-w))
    y=max(0,min(y,root.winfo_screenheight()-h-40))
    window.geometry(f'{w}x{h}+{x}+{y}')


class Splash(tk.Toplevel):
    """Three-second, lightweight notification. No grab, sleep or nested event loop."""
    def __init__(self,root,ico_text,duration_ms=3000):
        super().__init__(root)
        self.withdraw()
        self.title(f'UPDCHZ {VERSION}')
        self.transient(root)
        self.resizable(False,False)
        self.configure(background=BASE)
        self.protocol('WM_DELETE_WINDOW',self.destroy)
        self._job=None
        self._duration=max(.1,duration_ms/1000)
        s=_scale(self)
        card=ttk.Frame(self,style='Card.TFrame',padding=(round(24*s),round(15*s)))
        card.pack(fill='both',expand=True,padx=6,pady=6)
        size=round(96*s)
        self.logo=tk.Canvas(card,width=size,height=size,background=SURFACE,
                           highlightthickness=0,bd=0)
        self.logo.pack(pady=(4,10))
        self.photo=_icon(self,ico_text,round(77*s))
        if self.photo:
            self.logo.create_image(size/2,size/2,image=self.photo)
        else:
            self.logo.create_rectangle(size*.12,size*.12,size*.88,size*.88,
                                       fill='#FFDC24',outline='')
            self.logo.create_text(size/2,size/2,text='✓',font=('Segoe UI',28,'bold'),fill=GREEN)
        self._scan=self.logo.create_line(size*.15,size*.16,size*.85,size*.16,
                         fill='#FFFFFF',width=max(2,round(3*s)),state='hidden')
        self._badge=self.logo.create_oval(size*.68,size*.68,size*.98,size*.98,
                        fill=GREEN,outline=SURFACE,width=2,state='hidden')
        self._tick=self.logo.create_line(size*.745,size*.82,size*.805,size*.885,
                                       size*.925,size*.75,fill='#FFFFFF',
                                       width=max(2,round(3*s)),state='hidden')
        self._size=size
        self._fade=True
        ttk.Label(card,text='UPDCHZ',font=('Segoe UI',25,'bold'),foreground=GREEN).pack()
        ttk.Label(card,text='УПД и проверка кодов маркировки',foreground=MUTED).pack(pady=(2,10))
        ttk.Separator(card).pack(fill='x',pady=6)
        ttk.Label(card,text='Изготовлено',foreground=MUTED).pack(pady=(6,0))
        ttk.Label(card,text='Потаповым Владимиром',font=('Segoe UI',16,'bold')).pack(pady=(0,12))
        self.progress=tk.Canvas(card,height=max(4,round(5*s)),width=round(280*s),
                                bd=0,highlightthickness=0,background='#DCE8F5')
        self.progress.pack(fill='x',pady=(0,4))
        self._bar=self.progress.create_rectangle(0,0,0,round(5*s),fill=GREEN,outline='')
        ttk.Label(card,text='Запуск приложения',foreground=MUTED,font=('Segoe UI',9)).pack(pady=(0,5))
        button(card,'Продолжить',command=self.destroy,style='Green.TButton').pack(fill='x',pady=(5,0))
        self.bind('<Escape>',lambda _:self.destroy())
        _center(self,root)
        try:
            self.attributes('-alpha',.70)
        except tk.TclError:
            self._fade=False
        self.deiconify()
        skin_caption(self)
        self.lift()
        self._begin=time.monotonic()
        self._animate()

    def _animate(self):
        self._job=None
        elapsed=time.monotonic()-self._begin
        phase=min(1.,elapsed/self._duration)
        if phase>=1:
            self.destroy()
            return
        size=self._size
        if self._fade:
            try:
                self.attributes('-alpha',.70+.30*min(1,elapsed/.18))
            except tk.TclError:
                self._fade=False
            if elapsed>=.18:
                self._fade=False
        if .12<=phase<.66:
            y=size*(.16+.68*(phase-.12)/.54)
            self.logo.coords(self._scan,size*.15,y,size*.85,y)
            self.logo.itemconfigure(self._scan,state='normal')
        else:
            self.logo.itemconfigure(self._scan,state='hidden')
        state='normal' if phase>=.60 else 'hidden'
        self.logo.itemconfigure(self._badge,state=state)
        self.logo.itemconfigure(self._tick,state=state)
        self.progress.coords(self._bar,0,0,phase*self.progress.winfo_width(),self.progress.winfo_height())
        self._job=self.after(45,self._animate)

    def destroy(self):
        if self._job is not None:
            self.after_cancel(self._job)
            self._job=None
        super().destroy()


def show_splash(root,ico_text):
    if not getattr(root,'_upd_splash_shown',False):
        root._upd_splash_shown=True
        return Splash(root,ico_text)


def show_about(root,ico_text):
    old=getattr(root,'_upd_about',None)
    if old is not None and old.winfo_exists():
        old.lift()
        return old
    window=tk.Toplevel(root)
    root._upd_about=window
    window.withdraw()
    window.title('О программе')
    window.transient(root)
    window.configure(background=BASE)
    window.resizable(False,False)
    card=ttk.Frame(window,style='Card.TFrame',padding=18)
    card.pack(fill='both',expand=True,padx=6,pady=6)
    header=ttk.Frame(card)
    header.pack(fill='x',pady=(0,12))
    image=_icon(window,ico_text,round(46*_scale(window)))
    logo=ttk.Label(header,image=image,text='' if image else '✓')
    logo.image=image
    logo.pack(side='left',padx=(0,12))
    name=ttk.Frame(header)
    name.pack(side='left')
    ttk.Label(name,text=f'UPDCHZ {VERSION}',font=('Segoe UI',18,'bold'),foreground=GREEN).pack(anchor='w')
    ttk.Label(name,text='УПД и проверка кодов маркировки',foreground=MUTED).pack(anchor='w')
    ttk.Separator(card).pack(fill='x',pady=6)
    ttk.Label(card,text='Автор и разработчик',foreground=MUTED).pack(anchor='w')
    ttk.Label(card,text=AUTHOR,font=('Segoe UI',15,'bold')).pack(anchor='w',pady=(0,12))
    notice=tk.StringVar(master=window,value='')
    def copy(value):
        window.clipboard_clear()
        window.clipboard_append(value)
        notice.set('Скопировано')
    def open_link(url):
        # No network access on startup; browser only opens after an explicit click.
        import webbrowser
        try:
            if not webbrowser.open(url):
                copy(url)
        except (OSError,webbrowser.Error):
            copy(url)
    contact=ttk.Frame(card)
    contact.pack(fill='x')
    for row,(label,value,action) in enumerate((
        ('Email',EMAIL,lambda:open_link('mailto:'+EMAIL)),
        ('Telegram',TELEGRAM,lambda:copy(TELEGRAM)),
        ('GitHub','l3ol34jk/UPDCHZ',lambda:open_link(GITHUB)))):
        ttk.Label(contact,text=label,foreground=MUTED).grid(row=row,column=0,sticky='w',padx=(0,10),pady=3)
        button(contact,value,command=action).grid(row=row,column=1,sticky='ew',pady=3)
    contact.columnconfigure(1,weight=1)
    ttk.Label(card,textvariable=notice,foreground=GREEN,font=('Segoe UI',9)).pack(anchor='w',pady=3)
    ttk.Separator(card).pack(fill='x',pady=6)
    ttk.Label(card,text='© Владимир Потапов, 2026',foreground=MUTED,font=('Segoe UI',9)).pack(anchor='w')
    button(card,'Закрыть',command=window.destroy,style='Green.TButton').pack(fill='x',pady=(10,0))
    window.bind('<Escape>',lambda _:window.destroy())
    _center(window,root)
    window.deiconify()
    skin_caption(window)
    window.lift()
    return window
