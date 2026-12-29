"""Small native summary of the checked current state, independent of history."""
import tkinter as tk
from tkinter import ttk
from fluent_ui import MUTED, INK, SURFACE
from gismt_outline import tone

COLORS={'ok':('#D7F0DA','#14552D'),
        'warn':('#FFF1BD','#825600'),
        'bad':('#FDE1DE','#A12B23')}


class CurrentStatus(ttk.Frame):
    def __init__(self,parent):
        super().__init__(parent)
        self.columnconfigure(1,weight=1)
        self.mark=None
        self.checked_at=''
        self.state=tk.Label(self,anchor='w',font=('Segoe UI',11,'bold'),padx=7,pady=4,
                            background='#FFF1BD',foreground='#825600')
        self.state.grid(row=0,column=0,sticky='nsw')
        self.owner=ttk.Label(self,foreground=MUTED,justify='left',wraplength=550)
        self.owner.grid(row=0,column=1,sticky='ew',padx=(8,4))
        self.notice=tk.Label(self,anchor='w',justify='left',font=('Segoe UI',9),padx=7,pady=3,
                             background='#FFF1BD',foreground='#825600',wraplength=550)
        self.notice.grid(row=1,column=0,columnspan=2,sticky='ew',pady=(3,0))
        self.notice.grid_remove()
        self.bind('<Configure>',self._size)
        self.set_mark(None)

    def _size(self,event=None):
        width=event.width if event else self.winfo_width()
        for label,width in ((self.owner,max(100,width-self.state.winfo_reqwidth()-16)),
                            (self.notice,max(100,width-12))):
            if str(label.cget('wraplength'))!=str(width):
                label.configure(wraplength=width)

    def set_mark(self,mark,checked_at=''):
        self.mark=mark
        self.checked_at=checked_at
        self.set_notice('')
        if not mark:
            self.state.configure(text='Текущий статус: не проверен',
                                 background='#E8F2FE',foreground=INK)
            self.owner.configure(text='Владелец: —')
            return
        status=mark.get('status')
        name=mark.get('status_ru') or 'Не подтверждён'
        bg,fg=COLORS[tone(status)]
        self.state.configure(text='●  Текущий статус: '+name,background=bg,foreground=fg)
        owner=mark.get('owner_name') or ''
        inn=str(mark.get('owner_inn') or '')
        if inn and inn not in owner:
            owner=(owner+' · ' if owner else '')+'ИНН '+inn
        text='Владелец по проверке: '+(owner or 'Сведения не предоставлены')
        self.owner.configure(text=text)
        if self.winfo_width()>100:
            self._size()

    def set_notice(self,message):
        if message:
            self.notice.configure(text=message)
            self.notice.grid()
        else:
            self.notice.configure(text='')
            self.notice.grid_remove()
