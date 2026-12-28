"""Light Fluent-inspired theme for the original UPDCHZ desktop application.

All controls stay native Tk/ttk widgets with their usual keyboard behaviour.
Rounded image elements are generated locally; no external assets or packages.
"""
import tkinter as tk
from tkinter import ttk
from rounded_ui import _button_image, round_rect

BASE = '#E1EDFB'
SURFACE = '#F9FCFF'
INK = '#172536'
MUTED = '#536779'
BORDER = '#C5D8EE'
ROW = '#E8F2FE'
SELECTED = '#D0E5FC'
HEADER = '#DDECFD'
GREEN = '#08753D'


def _icon(root, name, color):
    """Small original line icons, scaled with the UI font rather than emoji."""
    size = 18
    im = tk.PhotoImage(master=root, width=size, height=size)
    def line(x1,y1,x2,y2,weight=1):
        steps=max(abs(x2-x1),abs(y2-y1),1)
        for i in range(steps+1):
            x=round(x1+(x2-x1)*i/steps); y=round(y1+(y2-y1)*i/steps)
            im.put(color,to=(max(0,x),max(0,y),min(size,x+weight),min(size,y+weight)))
    def poly(*points):
        for a,b in zip(points,points[1:]):
            line(*a,*b)
    if name=='folder':
        poly((2,14),(2,4),(7,4),(9,6),(15,6),(15,14),(2,14))
        line(3,8,14,8)
    elif name=='compare':
        poly((2,6),(15,6),(11,2))
        poly((15,12),(2,12),(6,16))
    elif name=='search':
        poly((6,2),(10,2),(13,5),(13,9),(10,12),(6,12),(3,9),(3,5),(6,2))
        line(11,11,16,16,2)
    elif name=='excel':
        poly((5,2),(15,2),(15,16),(5,16),(5,2))
        for y in (6,10,14):line(9,y,14,y)
        line(11,3,11,15)
        im.put(color,to=(1,5,9,13))
        # Cut an X using the background-like white for contrast.
        for i in range(5):
            for x in (2+i,6-i):
                im.put('#FFFFFF',to=(x,6+i,x+1,7+i))
    elif name=='clear':
        poly((3,14),(3,10),(6,7),(9,10),(6,15),(3,14))
        poly((6,7),(12,2),(15,3),(15,5),(9,10))
        line(2,16,15,16)
    elif name=='log':
        poly((4,2),(11,2),(14,5),(14,16),(4,16),(4,2))
        poly((11,2),(11,5),(14,5))
        for y in (8,11,14):line(6,y,12,y)
    elif name=='play':
        for y in range(3,15):
            right=5+int((6-abs(y-8.5))*1.6)
            im.put(color,to=(4,y,max(5,right),y+1))
    return im


def install_fluent(root,style=None):
    if getattr(root,'_fluent_images',None):
        return
    style=style or ttk.Style(root)
    style.theme_use('clam')
    root.configure(background=BASE)
    style.configure('.',font=('Segoe UI',10),background=SURFACE,foreground=INK)
    style.configure('TFrame',background=SURFACE)
    style.configure('Background.TFrame',background=BASE)
    style.configure('TLabel',background=SURFACE,foreground=INK,font=('Segoe UI',10))
    style.configure('Background.TLabel',background=BASE,foreground=MUTED,font=('Segoe UI',9))
    style.configure('Title.TLabel',font=('Segoe UI',13,'bold'),background=SURFACE,foreground=INK)
    style.configure('TCheckbutton',background=SURFACE,foreground=INK,indicatorcolor='#FFFFFF',padding=(0,2))
    style.map('TCheckbutton',indicatorcolor=[('selected',GREEN)],foreground=[('disabled','#8796A6')])
    style.configure('TScrollbar',background='#C8D9EA',troughcolor=SURFACE,arrowcolor=MUTED,
                    bordercolor=SURFACE,lightcolor=SURFACE,darkcolor=SURFACE)
    style.configure('TEntry',fieldbackground='#FFFFFF',foreground=INK,insertcolor=INK,padding=(7,3))
    style.configure('TCombobox',fieldbackground='#FFFFFF',background='#E8EFF8',
                    foreground=INK,arrowcolor=INK,insertcolor=INK,padding=(7,3),
                    bordercolor=BORDER,lightcolor='#FFFFFF',darkcolor='#FFFFFF',
                    selectbackground=SELECTED,selectforeground=INK)
    style.map('TCombobox',fieldbackground=[('disabled','#EEF3F8'),('readonly','#FFFFFF')],
              foreground=[('disabled','#8796A6')])
    root.option_add('*TCombobox*Listbox.background','#FFFFFF')
    root.option_add('*TCombobox*Listbox.foreground',INK)
    root.option_add('*TCombobox*Listbox.selectBackground',SELECTED)
    root.option_add('*TCombobox*Listbox.selectForeground',INK)
    images=[]
    def element(name, variants, radius=8, border=10):
        parts=[_button_image(root,*pair,size=30,radius=radius) for pair in variants]
        images.extend(parts)
        states=[('disabled',parts[1]),('pressed',parts[2]),('focus',parts[3]),('active',parts[4])] if len(parts)==5 else []
        style.element_create(name,'image',parts[0],*states,border=border,sticky='nsew')

    # A full-window stretched transparent PhotoImage is very costly on Windows.
    # Use a native solid surface for the large cards, keep rounded control images.
    style.layout('Card.TFrame',[('Frame.border',{'sticky':'nsew'})])
    style.configure('Card.TFrame',background=SURFACE,bordercolor=BORDER,
                    lightcolor=BORDER,darkcolor=BORDER,relief='solid',borderwidth=1,padding=6)
    element('UPDFluentEntry',[('#FFFFFF','#B8CBE0'),('#EEF3F8','#D5E0EC'),
                              ('#FFFFFF','#86ABD1'),('#FFFFFF','#6599CC'),('#FFFFFF','#9CBBDC')])
    style.layout('TEntry',[('UPDFluentEntry',{'sticky':'nsew','children':[
        ('Entry.padding',{'sticky':'nsew','children':[('Entry.textarea',{'sticky':'nsew'})]})]})])
    # Real readonly combobox list, arrow and keyboard handling retained.
    element('UPDFluentCombo',[('#FFFFFF','#B8CBE0'),('#EEF3F8','#D5E0EC'),
                              ('#FFFFFF','#86ABD1'),('#FFFFFF','#6599CC'),('#FFFFFF','#9CBBDC')])
    style.layout('TCombobox',[('UPDFluentCombo',{'sticky':'nsew','children':[
        ('Combobox.downarrow',{'side':'right','sticky':'ns'}),
        ('Combobox.padding',{'sticky':'nsew','children':[('Combobox.textarea',{'sticky':'nsew'})]})]})])
    # Style role -> default, disabled, pressed, focus, active.
    palettes={
      'TButton':('UPDFluentNeutral',('#E8EFF8','#C9D8E9'),('#F1F4F8','#DAE3EE'),
                 ('#D2E2F3','#ADC8E6'),('#E8EFF8','#5391CB'),('#DBE8F7','#B3CDE9')),
      'SoftGreen.TButton':('UPDFluentSoft',('#D9F6E2','#B7DEC3'),('#E6F1E9','#D6E4DC'),
                 ('#BDEBCB','#A4D7B3'),('#D9F6E2','#439864'),('#C8F0D5','#A4D7B3')),
      'Green.TButton':('UPDRoundGreen',('#08733F','#086338'),('#98B5A5','#98B5A5'),
                 ('#075B32','#075B32'),('#08733F','#226AB5'),('#0A8247','#0A8247')),
      'Tab.TButton':('UPDFluentTab',('#EAF3FF','#CFDFF0'),('#E9F0F7','#DDE5EE'),
                 ('#DDEBFB','#C3D7EE'),('#EAF3FF','#6599CC'),('#DDEBFB','#C3D7EE')),
      'Selected.Tab.TButton':('UPDFluentTabSelected',(SELECTED,'#BDD8F2'),('#DCE8F6','#CDDBE9'),
                 ('#BCD9F7','#A9C9E9'),(SELECTED,'#6599CC'),('#C5DFF9','#AECFF1')),
    }
    for name,(el,*states) in palettes.items():
        element(el,states)
        style.layout(name,[(el,{'sticky':'nsew','children':[('Button.padding',{'sticky':'nsew',
                     'children':[('Button.label',{'sticky':'nsew'})]})]})])
        primary=name=='Green.TButton'; emphasis=primary or name in ('SoftGreen.TButton','Selected.Tab.TButton')
        style.configure(name,padding=(10,3),
                        font=('Segoe UI',10,'bold' if emphasis else 'normal'))
        style.map(name,foreground=[('disabled','#E9F1EC' if primary else '#8493A2'),
                                   ('!disabled','#FFFFFF' if primary else INK)])
    root._fluent_images=images
    root._fluent_icons={}
    for key in ('folder','search','excel','clear','log','play','compare'):
        root._fluent_icons[key]=_icon(root,key,'#FFFFFF' if key=='play' else '#234B61')
    # Maintain a dedicated rounded progress surface without a third-party widget.


def button(parent, text, command=None, *, style='TButton', icon=None, **kw):
    root=parent.winfo_toplevel()
    image=getattr(root,'_fluent_icons',{}).get(icon)
    if image is not None:
        kw.update(image=image,compound='left')
    return ttk.Button(parent,text=text,command=command,style=style,**kw)


class Progress(tk.Canvas):
    def __init__(self,parent,maximum=100):
        super().__init__(parent,height=12,background=BASE,highlightthickness=0,bd=0)
        self.maximum=maximum
        self.value=0.0
        self._painted=None
        self._pending=None
        self.bind('<Configure>',self.schedule)
        self.bind('<Destroy>',self._cancel,add='+')
    def configure(self,cnf=None,**kw):
        if cnf is None and not kw:
            return super().configure()
        if 'value' in kw:
            self.value=max(0,min(self.maximum,float(kw.pop('value'))))
            self.schedule()
        if cnf is not None or kw:
            return super().configure(cnf,**kw)
    config=configure
    def _cancel(self,event=None):
        if self._pending is not None:
            self.after_cancel(self._pending)
            self._pending=None
    def schedule(self,event=None):
        if self._pending is None:
            self._pending=self.after(30,self.paint)
    def paint(self):
        self._pending=None
        w,h=self.winfo_width(),self.winfo_height()
        state=(w,h,self.value)
        if w<2 or h<2 or self._painted==state:return
        self._painted=state
        self.delete('all')
        round_rect(self,0,1,w-1,h-1, r=h/2,fill='#C9D8E9',outline='')
        fill=(w-1)*self.value/self.maximum
        if fill>0:
            round_rect(self,0,1,fill,h-1,r=min(h/2,fill/2),fill=GREEN,outline='')


def skin_caption(root):
    """Use a native Windows caption tint when DWM supports it; no custom title bar."""
    import sys
    if sys.platform!='win32':
        return
    try:
        import ctypes
        from ctypes import wintypes
        user=ctypes.windll.user32
        user.GetAncestor.argtypes=(wintypes.HWND,wintypes.UINT)
        user.GetAncestor.restype=wintypes.HWND
        hwnd=user.GetAncestor(root.winfo_id(),2)
        def color(hexcolor):
            r,g,b=(int(hexcolor[i:i+2],16) for i in (1,3,5))
            return wintypes.DWORD(r|(g<<8)|(b<<16))
        dwm=ctypes.windll.dwmapi.DwmSetWindowAttribute
        dwm.argtypes=(wintypes.HWND,wintypes.DWORD,ctypes.c_void_p,wintypes.DWORD)
        for attr,c in ((35,BASE),(36,INK)):
            value=color(c)
            dwm(hwnd,attr,ctypes.byref(value),ctypes.sizeof(value))
    except (OSError,AttributeError,tk.TclError):
        pass
