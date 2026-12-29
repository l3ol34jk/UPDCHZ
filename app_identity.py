"""Local, non-modal launch notification and the public project contact card."""
import base64
import struct
import time
import tkinter as tk
from tkinter import ttk
from fluent_ui import BASE, SURFACE, INK, MUTED, BORDER, GREEN, button, skin_caption

VERSION = '2.8'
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


def _dialog_scale(window):
    # Keep dialogs legible and usable on small work areas with high DPI.
    return max(1.,min(_scale(window),window.winfo_screenwidth()/900,
                      window.winfo_screenheight()/760,1.8))


def _dialog_font(window, size, weight='normal'):
    return ('Segoe UI',-max(10,round(size*_dialog_scale(window))),weight)


def _dialog_styles(window):
    style=ttk.Style(window)
    for name in ('AboutAction.TButton','AboutPrimary.Green.TButton','ActivatePrimary.Green.TButton'):
        style.configure(name,font=_dialog_font(window,14,'bold' if 'Primary' in name else 'normal'),padding=(8,4))
    style.configure('Dialog.TEntry',font=_dialog_font(window,15),padding=(7,5))


class ConversionDemo(ttk.Frame):
    """Four-stage illustration; runs only while About is visible."""
    LABELS=('УПД / ZIP','КИЗ / КИТУ','ГИС МТ','Excel')
    MESSAGES=('Распаковываем УПД…','Извлекаем коды маркировки…',
              'Получаем сведения из ГИС МТ…','Формируем таблицу Excel…')
    DONE='✓  Готово! Из УПД — в порядок.'
    COLORS=('#E9B832','#3779BD','#3779BD',GREEN)
    LIGHT=('#FFF3CE','#E2EFFD','#E2EFFD','#DCF4E7')
    DURATION=4.0

    def __init__(self,parent,width):
        super().__init__(parent)
        self._job=None
        self._running=False
        self._last=None
        self.width=width
        self.height=max(76,round(90*_dialog_scale(self)))
        self.canvas=tk.Canvas(self,width=width,height=self.height,
                              background='#F0F6FD',highlightthickness=0,bd=0)
        self.canvas.pack(fill='x')
        self.canvas.bind('<Configure>',self._layout)
        line=ttk.Frame(self)
        line.pack(fill='x',pady=(5,0))
        self.message=tk.StringVar(master=self)
        ttk.Label(line,textvariable=self.message,foreground=GREEN,font=_dialog_font(self,12,'bold')).pack(side='left',fill='x',expand=True)
        button(line,'↻ Повторить анимацию',command=self.restart,style='AboutAction.TButton').pack(side='right')
        self.bind('<Destroy>',self._on_destroy,add='+')
        self._layout()
        self.restart()

    def _layout(self,event=None):
        c=self.canvas
        w=event.width if event else self.width
        h=event.height if event else self.height
        c.delete('all')
        self.centers=[w*(i+.5)/4 for i in range(4)]
        self.top=h*.36
        r=min(w/13,h*.29)
        self.nodes=[]
        self.glyphs=[]
        self.links=[]
        for i in range(3):
            x1,x2=self.centers[i:i+2]
            self.links.append(c.create_line(x1+r+3,self.top,x2-r-5,self.top,
                fill=BORDER,width=2,arrow='last',arrowshape=(7,8,3)))
        for i,x in enumerate(self.centers):
            self.nodes.append(c.create_oval(x-r,self.top-r,x+r,self.top+r,
                fill=self.LIGHT[i],outline=BORDER,width=1))
            self.glyphs.append(c.create_text(x,self.top,text=('ZIP','≡','ЧЗ','X')[i],
                font=_dialog_font(self,17,'bold'),fill=MUTED))
            c.create_text(x,h*.75,text=self.LABELS[i],font=_dialog_font(self,12,'bold'),fill=INK)
        self.track=c.create_rectangle(12,h-5,w-12,h-2,fill='#D4E3F2',outline='')
        self.bar=c.create_rectangle(12,h-5,12,h-2,fill=GREEN,outline='')
        self.dot=c.create_oval(0,0,0,0,fill=GREEN,outline='',state='hidden')
        self._cw=w
        self._ch=h
        self._last=None
        self._draw(getattr(self,'_phase',0.0))

    def _draw(self,phase):
        self._phase=phase
        c=self.canvas
        stage=min(3,int(phase*4))
        done=phase>=1
        if self._last!=(stage,done):
            for i,node in enumerate(self.nodes):
                active=i<=stage
                c.itemconfigure(node,fill=self.COLORS[i] if active else self.LIGHT[i],
                                    outline=self.COLORS[i] if active else BORDER)
                c.itemconfigure(self.glyphs[i],fill='#FFFFFF' if active else MUTED)
            for i,link in enumerate(self.links):
                c.itemconfigure(link,fill=GREEN if i<stage or done else BORDER)
            self.message.set(self.DONE if done else self.MESSAGES[stage])
            self._last=(stage,done)
        h,w=self._ch,self._cw
        c.coords(self.bar,12,h-5,12+(w-24)*phase,h-2)
        if done:
            c.itemconfigure(self.dot,state='hidden')
        else:
            x=self.centers[0]+(self.centers[-1]-self.centers[0])*phase
            y=h*.055
            c.coords(self.dot,x-3,y-3,x+3,y+3)
            c.itemconfigure(self.dot,state='normal')

    def restart(self):
        self.stop()
        self._running=True
        self._start=time.monotonic()
        self._last=None
        self._tick()

    def _tick(self):
        self._job=None
        if not self._running:
            return
        phase=min(1.,(time.monotonic()-self._start)/self.DURATION)
        self._draw(phase)
        if phase>=1:
            self._running=False
        else:
            self._job=self.after(65,self._tick)

    def stop(self):
        self._running=False
        if self._job is not None:
            self.after_cancel(self._job)
            self._job=None

    def _on_destroy(self,event):
        if event.widget is self:
            self.stop()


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
    s=_dialog_scale(window)
    _dialog_styles(window)
    w=min(round(660*s),window.winfo_screenwidth()-44)
    w=max(340,w)
    outer=ttk.Frame(window,style='Background.TFrame',padding=6)
    outer.pack(fill='both',expand=True)
    # A scrollable card keeps every contact and the close button accessible
    # even on a short screen or with Windows display scaling enabled.
    viewport=tk.Canvas(outer,width=w,background=SURFACE,bd=0,highlightthickness=0)
    viewport.pack(side='left',fill='both',expand=True)
    scroll=ttk.Scrollbar(outer,orient='vertical',command=viewport.yview)
    viewport.configure(yscrollcommand=scroll.set)
    card=ttk.Frame(viewport,style='Card.TFrame',padding=12)
    inner=viewport.create_window(0,0,anchor='nw',window=card,width=w)
    def reflow(event=None):
        viewport.configure(scrollregion=viewport.bbox('all'))
    card.bind('<Configure>',reflow)
    viewport.bind('<Configure>',lambda e:viewport.itemconfigure(inner,width=e.width))
    def wheel(event):
        viewport.yview_scroll(-int(event.delta/120) if event.delta else 0,'units')
    window.bind('<MouseWheel>',wheel)
    header=tk.Frame(card,background='#102E4D',padx=14,pady=10)
    header.pack(fill='x',pady=(0,10))
    image=_icon(window,ico_text,round(48*s))
    logo=tk.Label(header,image=image,text='' if image else '✓',background='#102E4D',foreground='#FFDC24')
    logo.image=image
    logo.pack(side='left',padx=(0,12))
    name=tk.Frame(header,background='#102E4D')
    name.pack(side='left',fill='x',expand=True)
    tk.Label(name,text=f'UPDCHZ {VERSION}',font=_dialog_font(window,25,'bold'),
        foreground='white',background='#102E4D').pack(anchor='w')
    tk.Label(name,text='Автоматизация работы с кодами маркировки',font=_dialog_font(window,14),
        foreground='#D5E7F7',background='#102E4D',wraplength=max(200,w-110),justify='left').pack(anchor='w')
    window.demo=ConversionDemo(card,w-32)
    window.demo.pack(fill='x',pady=(0,10))
    ttk.Separator(card).pack(fill='x',pady=(0,8))
    ttk.Label(card,text='Для чего создана программа?',font=_dialog_font(window,18,'bold')).pack(anchor='w')
    ttk.Label(card,text='UPDCHZ — инструмент автоматизации работы с товарной маркировкой, предназначенный для сокращения времени обработки УПД, проверки кодов и выявления расхождений при поставках.',
        font=_dialog_font(window,14),wraplength=w-36,justify='left').pack(anchor='w',pady=(4,9))
    features=ttk.Frame(card)
    features.pack(fill='x')
    for col in range(2):
        features.columnconfigure(col,weight=1,uniform='feature')
    texts=(
        ('Извлечение КИЗ и КИТУ','Массовая обработка УПД и ZIP-архивов.'),
        ('Проверка в «Честном знаке»','Статусы, владельцы, история движения и сведения об отгрузках.'),
        ('Сравнение кодов маркировки','Выявление пересорта, расхождений и дубликатов.'),
        ('Формирование Excel','Структурированные отчёты для дальнейшей работы.'),
    )
    for i,(title,desc) in enumerate(texts):
        frame=ttk.Frame(features,padding=(4,3))
        frame.grid(row=i//2,column=i%2,sticky='nsew',padx=2,pady=2)
        ttk.Label(frame,text='✓  '+title,font=_dialog_font(window,14,'bold'),foreground=GREEN,
            wraplength=(w-55)//2,justify='left').pack(anchor='w')
        ttk.Label(frame,text=desc,foreground=MUTED,font=_dialog_font(window,12),
            wraplength=(w-55)//2,justify='left').pack(anchor='w',pady=(2,0))
    foot=tk.Frame(card,background='#E0F4E9',padx=10,pady=7)
    foot.pack(fill='x',pady=(7,8))
    for txt,font in (('Меньше ручной работы. Больше времени на решение задач.',_dialog_font(window,14,'bold')),
                     ('Программа анализирует данные ГИС МТ, не изменяя их.',_dialog_font(window,12))):
        tk.Label(foot,text=txt,font=font,foreground='#155937',background='#E0F4E9',
                 wraplength=w-54,justify='left').pack(anchor='w')
    ttk.Label(card,text='Автор и разработчик',foreground=MUTED,font=_dialog_font(window,12)).pack(anchor='w')
    ttk.Label(card,text=AUTHOR,font=_dialog_font(window,18,'bold')).pack(anchor='w',pady=(0,4))
    notice=tk.StringVar(master=window,value='')
    def copy(value):
        window.clipboard_clear()
        window.clipboard_append(value)
        notice.set('Скопировано')
    def open_link(url):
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
        ttk.Label(contact,text=label,foreground=MUTED,font=_dialog_font(window,13)).grid(row=row,column=0,sticky='w',padx=(0,10),pady=1)
        button(contact,value,command=action,style="AboutAction.TButton").grid(row=row,column=1,sticky='ew',pady=1)
    contact.columnconfigure(1,weight=1)
    bottom=ttk.Frame(card)
    bottom.pack(fill='x',pady=(6,0))
    ttk.Label(bottom,text='© Владимир Потапов, 2026',foreground=MUTED,font=_dialog_font(window,12)).pack(side='left')
    ttk.Label(bottom,textvariable=notice,foreground=GREEN,font=_dialog_font(window,12)).pack(side='right')
    def close():
        window.demo.stop()
        window.destroy()
    button(card,'Закрыть',command=close,style='AboutPrimary.Green.TButton').pack(fill='x',pady=(7,0))
    window.protocol('WM_DELETE_WINDOW',close)
    window.bind('<Escape>',lambda _:close())
    window.update_idletasks()
    height=min(card.winfo_reqheight(),max(320,window.winfo_screenheight()-110))
    viewport.configure(height=height)
    if card.winfo_reqheight()>height:
        scroll.pack(side='right',fill='y')
    reflow()
    _center(window,root)
    window.deiconify()
    skin_caption(window)
    window.lift()
    return window
