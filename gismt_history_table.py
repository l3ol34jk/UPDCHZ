"""Resizable, scrollable four-column history with colored rounded operation labels."""
import tkinter as tk
from tkinter import ttk, font, messagebox
from rounded_ui import round_rect
from fluent_ui import SURFACE, INK, MUTED, ROW, SELECTED, HEADER, BORDER

HEADERS=('Дата и время','Операция / статус','Участники / КИТУ','УПД / ID')
PALETTE={
    'ok':('#D7F0DA','#14552D'),
    'warn':('#FFF1BD','#825600'),
    'bad':('#FDE1DE','#A12B23'),
    'transfer':('#D8EBFC','#185784'),
}


class HistoryTable(ttk.Frame):
    def __init__(self,parent):
        super().__init__(parent)
        self.open_package=None
        self.rows=[]
        self.message=tk.StringVar(master=self,value='')
        self.selected=None
        self.row_bounds=[]
        self.normal=font.Font(root=self,family='Segoe UI',size=10)
        self.strong=font.Font(root=self,family='Segoe UI',size=10,weight='bold')
        self.header=tk.Canvas(self,height=32,background=SURFACE,highlightthickness=0)
        self.header.grid(row=0,column=0,sticky='ew')
        self.canvas=tk.Canvas(self,height=118,background=SURFACE,highlightthickness=0,takefocus=True)
        self.canvas.grid(row=1,column=0,sticky='nsew')
        self.scroll=ttk.Scrollbar(self,orient='vertical',command=self.canvas.yview)
        self.scroll.grid(row=1,column=1,sticky='ns')
        self.canvas.configure(yscrollcommand=self.scroll.set)
        self.columnconfigure(0,weight=1)
        self.rowconfigure(1,weight=1)
        self.footer=ttk.Label(self,textvariable=self.message,foreground=MUTED,
                              font=('Segoe UI',9),wraplength=550)
        self.footer.grid(row=2,column=0,columnspan=2,sticky='ew',padx=4,pady=(2,0))
        self.canvas.bind('<Configure>',self._schedule)
        self.header.bind('<Configure>',self._schedule)
        self.canvas.bind('<MouseWheel>',self._wheel)
        self.canvas.bind('<Button-4>',lambda e:self.canvas.yview_scroll(-2,'units'))
        self.canvas.bind('<Button-5>',lambda e:self.canvas.yview_scroll(2,'units'))
        self.canvas.bind('<Button-1>',self._select)
        self.canvas.bind('<Double-Button-1>',lambda e:self.details())
        self.canvas.bind('<Return>',lambda e:self.details())
        self.canvas.bind('<Control-c>',lambda e:self.copy())
        self.canvas.bind('<Up>',lambda e:self._move(-1))
        self.canvas.bind('<Down>',lambda e:self._move(1))
        menu=tk.Menu(self,tearoff=False)
        menu.add_command(label='Подробности события',command=self.details)
        menu.add_command(label='Копировать событие',command=self.copy)
        menu.add_command(label='Копировать КИТУ',command=self.copy_package)
        menu.add_command(label='Текущий состав КИТУ',command=self.composition)
        self.canvas.bind('<Button-3>',lambda e:(self._select(e),menu.tk_popup(e.x_root,e.y_root)))
        self._pending=None
        self._rendered_width=None
        self._row_backgrounds=[]
        self._dirty=True

    def destroy(self):
        if self._pending is not None:
            self.after_cancel(self._pending)
            self._pending=None
        super().destroy()

    def show_message(self,text):
        self.rows=[]
        self.selected=None
        self._dirty=True
        self.message.set(text)
        self.canvas.yview_moveto(0)
        self._schedule()

    def show_rows(self,rows):
        self.rows=list(rows)
        self.selected=None
        self._dirty=True
        count=len(self.rows)
        self.message.set(f'Доступных событий: {count} · Двойной щелчок — подробности')
        self.canvas.yview_moveto(0)
        self._schedule()

    def _schedule(self,event=None):
        if self._pending is None:
            self._pending=self.after(40,self._render)

    def _render(self):
        self._pending=None
        w=self.canvas.winfo_width()
        if w < 60:
            return
        if not self._dirty and self._rendered_width==w:
            return
        self._dirty=False
        self._rendered_width=w
        self.footer.configure(wraplength=max(100,w))
        # Reserve practical widths; wrap company names and long document numbers.
        date=max(self.strong.measure(HEADERS[0])+24,self.normal.measure('00:00:00 МСК')+25)
        op=max(self.strong.measure(HEADERS[1])+20,int(w*.23))
        doc=max(self.strong.measure(HEADERS[3])+24,int(w*.16))
        participants=max(50,w-date-op-doc)
        xs=[0,date,date+op,date+op+participants,w]
        hh=max(30,self.strong.metrics('linespace')+13)
        self.header.configure(height=hh)
        self.header.delete('all')
        round_rect(self.header,1,1,w-1,hh-1,r=7,fill=HEADER,outline=BORDER)
        if any(self.strong.measure(t)>xs[i+1]-xs[i]-18 for i,t in enumerate(HEADERS)):
            hh=2*self.strong.metrics('linespace')+13
            self.header.configure(height=hh)
            self.header.delete('all')
            round_rect(self.header,1,1,w-1,hh-1,r=7,fill=HEADER,outline=BORDER)
        for i,title in enumerate(HEADERS):
            self.header.create_text(xs[i]+9,hh/2,text=title,font=self.strong,fill=INK,
                                    anchor='w',width=max(10,xs[i+1]-xs[i]-18))
        c=self.canvas
        c.delete('all')
        self.row_bounds=[]
        self._row_backgrounds=[]
        y=0
        if not self.rows:
            c.configure(scrollregion=(0,0,w,1))
            self.scroll.set(0,1)
            return
        for n,row in enumerate(self.rows):
            doc=row.number
            if row.doc_id:
                short=row.doc_id if len(row.doc_id)<=12 else row.doc_id[:8]+'…'
                doc=(doc+'\n' if doc!='—' else '')+'ID '+short
            moment=row.moment or row.date
            if moment.endswith(' МСК'):
                moment=moment[:-4].replace(' ','\n',1)
                if self.normal.measure('00:00:00 МСК')<=date-22:
                    moment+=' МСК'
                else:
                    moment+=' мск'
            fields=(moment,row.operation,row.participants,doc)
            ids=[]
            for i,value in enumerate(fields):
                # Canvas computes actual multiline layout; no company names truncated.
                f=self.strong if i==1 else self.normal
                left=xs[i]+(16 if i==1 else 9)
                width=max(10,xs[i+1]-left-(16 if i==1 else 9))
                ids.append(c.create_text(left,y+7,text=value,font=f,
                             fill=INK,anchor='nw',width=width,tags=(f'row{n}',)))
            height=max(32,max(c.bbox(i)[3]-c.bbox(i)[1] for i in ids)+16)
            y2=y+height
            selected=n==self.selected
            row_bg=SELECTED if selected else (ROW if n%2 else SURFACE)
            bg=c.create_rectangle(1,y,w-1,y2,fill=row_bg,outline='',tags=(f'row{n}',))
            c.tag_lower(bg)
            self._row_backgrounds.append(bg)
            x1,t1,x2,t2=c.bbox(ids[1])
            badge_bg,badge_fg=PALETTE.get(row.color,PALETTE['warn'])
            b=round_rect(c,x1-6,t1-3,min(xs[2]-5,x2+6),t2+3,r=7,
                         fill=badge_bg,outline='',tags=(f'row{n}',))
            c.tag_lower(b,ids[1])
            c.itemconfigure(ids[1],fill=badge_fg)
            c.create_line(1,y2-1,w-1,y2-1,fill=BORDER)
            for divider in xs[1:-1]:
                c.create_line(divider,y,divider,y2,fill='#DCE8F5')
            self.row_bounds.append((y,y2))
            y=y2
        c.configure(scrollregion=(0,0,w,y),yscrollincrement=max(8,self.normal.metrics('linespace')))
        # Avoid requesting more space for long history.
        if y<=c.winfo_height():
            c.yview_moveto(0)

    def _wheel(self,event):
        self.canvas.yview_scroll(-int(event.delta/120) or (-1 if event.delta>0 else 1),'units')
        return 'break'

    def _select(self,event):
        self.canvas.focus_set()
        y=self.canvas.canvasy(event.y)
        for i,(a,b) in enumerate(self.row_bounds):
            if a<=y<b:
                self._set_selection(i)
                break

    def _set_selection(self,index):
        old=self.selected
        self.selected=index
        for n in {old,index}:
            if n is not None and n<len(self._row_backgrounds):
                self.canvas.itemconfigure(self._row_backgrounds[n],fill=SELECTED if n==index else (ROW if n%2 else SURFACE))

    def _move(self,step):
        if self.rows:
            self._set_selection(max(0,min(len(self.rows)-1,(self.selected if self.selected is not None else -1)+step)))
            if self.row_bounds:
                top,bottom=self.row_bounds[self.selected]
                viewstart=self.canvas.canvasy(0)
                viewheight=self.canvas.winfo_height()
                total=self.row_bounds[-1][1]
                if top<viewstart:
                    self.canvas.yview_moveto(top/max(1,total))
                elif bottom>viewstart+viewheight:
                    self.canvas.yview_moveto((bottom-viewheight)/max(1,total))
        return 'break'

    def details(self):
        if self.selected is not None and 0<=self.selected<len(self.rows):
            row=self.rows[self.selected]
            panel=tk.Toplevel(self)
            panel.title('Подробности события')
            panel.transient(self.winfo_toplevel())
            from tkinter.scrolledtext import ScrolledText
            body=ScrolledText(panel,width=58,height=15,font=('Segoe UI',10),wrap='word',padx=10,pady=8)
            body.pack(fill='both',expand=True)
            body.insert('1.0',row.details)
            body.configure(state='disabled')
            if row.package:
                ttk.Button(panel,text='Копировать КИТУ',command=lambda:self._clip(row.package)).pack(side='left')
                ttk.Button(panel,text='Текущий состав КИТУ',command=lambda:self._open(row)).pack(side='left')
            if row.doc_id:
                ttk.Button(panel,text='Копировать ID',command=lambda:self._clip(row.doc_id)).pack(side='right')
            panel.bind('<Escape>',lambda e:panel.destroy())
        return 'break'

    def copy(self):
        if self.selected is not None and 0<=self.selected<len(self.rows):
            self.clipboard_clear()
            self.clipboard_append(self.rows[self.selected].details)
        return 'break'

    def _clip(self,value):
        self.clipboard_clear()
        self.clipboard_append(value)

    def copy_package(self):
        if self.selected is not None and self.rows[self.selected].package:
            self._clip(self.rows[self.selected].package)

    def _open(self,row):
        if self.open_package and row.package and any(r is row for r in self.rows):
            self.open_package(row.package)
        else:
            messagebox.showinfo('Состав','Выберите актуальную строку с КИТУ.',parent=self)

    def composition(self):
        if self.selected is not None:
            self._open(self.rows[self.selected])
