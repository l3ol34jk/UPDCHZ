"""Native, font-aware status panel: no fixed-position overlapping canvas text."""
import tkinter as tk
from tkinter import ttk
from fluent_ui import SURFACE, INK, MUTED, ROW

COLORS=('#119E52','#F6B912','#E6433F')
LABELS=('В обороте','Прочие / не подтверждены','Выбыли / ошибки')


class StatusPanel(ttk.Frame):
    def __init__(self,parent):
        super().__init__(parent)
        self.totals=(0,)*8
        self.columnconfigure(1,weight=1)
        self.title=ttk.Label(self,text='КИЗ   0       КИТУ   0',font=('Segoe UI',13,'bold'))
        self.title.grid(row=0,column=0,columnspan=2,sticky='w',padx=5,pady=(0,3))
        ttk.Label(self,text='КИЗ  |  КИТУ',foreground=MUTED).grid(row=0,column=2,sticky='e',padx=5)
        self.strip=tk.Canvas(self,height=8,background=ROW,bd=0,highlightthickness=0)
        self.strip.grid(row=1,column=0,columnspan=3,sticky='ew',padx=5,pady=(0,3))
        self.segments=[self.strip.create_rectangle(0,0,0,0,fill=c,outline='') for c in COLORS]
        self.counts=[]
        self.names=[]
        for i,(name,color) in enumerate(zip(LABELS,COLORS),2):
            marker=ttk.Label(self,text='■',foreground=color,font=('Segoe UI',11))
            marker.grid(row=i,column=0,sticky='w',padx=(5,4),pady=1)
            label=ttk.Label(self,text=name)
            label.grid(row=i,column=1,sticky='w',pady=1)
            value=ttk.Label(self,text='0  |  0',font=('Segoe UI',11,'bold'),anchor='e')
            value.grid(row=i,column=2,sticky='e',padx=5,pady=1)
            self.names.append(label)
            self.counts.append(value)
        self.strip.bind('<Configure>',self._paint)

    def set_totals(self,totals):
        totals=tuple(totals)
        if totals==self.totals:
            return
        self.totals=totals
        marks,packs,*counts=totals
        self.title.configure(text=f'КИЗ   {marks}       КИТУ   {packs}')
        for i,widget in enumerate(self.counts):
            widget.configure(text=f'{counts[i]}  |  {counts[i+3]}')
        self._paint()

    def _paint(self,event=None):
        w,h=self.strip.winfo_width(),self.strip.winfo_height()
        x=0
        for segment,count in zip(self.segments,self.totals[2:5]):
            right=x+w*count/max(1,self.totals[0])
            self.strip.coords(segment,x,0,right,h)
            x=right
