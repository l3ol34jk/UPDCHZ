"""Native ttk buttons with scalable, rounded image borders and keyboard focus."""
import math
import tkinter as tk
from tkinter import ttk


def _button_image(root, bg, border, size=26, radius=7):
    image = tk.PhotoImage(master=root,width=size,height=size)
    # Transparent corners; a single stretched central pixel keeps corners round.
    for y in range(size):
        d = radius-y-.5 if y < radius else y-(size-radius)+.5 if y >= size-radius else 0
        left = math.ceil(radius-math.sqrt(max(0, radius*radius-d*d))-.5)
        right = size-left
        if right > left:
            image.put(border,to=(left,y,right,y+1))
        if 0 < y < size-1 and right-left > 2:
            d2 = max(0, d)
            inner = 1+math.ceil((radius-1)-math.sqrt(max(0,(radius-1)**2-d2*d2))-.5)
            if inner < size-inner:
                image.put(bg,to=(inner,y,size-inner,y+1))
    return image


def install_rounded_buttons(root, style=None):
    if getattr(root,'_upd_round_images',None):
        return
    style=style or ttk.Style(root)
    images=[]
    palettes=(
        ('TButton','UPDRoundLight',('#FFFFFF','#9FAEA6'),('#E5F2E9','#82AA92'),
         ('#C7E4D1','#34734A'),('#F2F4F2','#CDD5D0'),('#FFFFFF','#146539')),
        ('Green.TButton','UPDRoundGreen',('#075B38','#075B38'),('#087144','#087144'),
         ('#004828','#004828'),('#82968A','#82968A'),('#075B38','#B0D9B9')),
    )
    for name,element,*colors in palettes:
        variants=[_button_image(root,*pair) for pair in colors]
        images.extend(variants)
        normal,hover,pressed,disabled,focus=variants
        style.element_create(element,'image',normal,('disabled',disabled),('pressed',pressed),
                             ('focus',focus),('active',hover),border=9,sticky='nsew')
        style.layout(name,[(element,{'sticky':'nsew','children':[
            ('Button.padding',{'sticky':'nsew','children':[('Button.label',{'sticky':'nsew'})]})]})])
        style.configure(name,padding=(11,6),font=('Segoe UI',10,'bold' if name=='Green.TButton' else 'normal'))
        style.map(name,foreground=[('disabled','#758078' if name=='TButton' else '#EDF1EE'),
                                   ('!disabled','#1A2920' if name=='TButton' else '#FFFFFF')])
    root._upd_round_images=images


def round_rect(canvas,x1,y1,x2,y2,r=8,**kwargs):
    r=min(r,(x2-x1)/2,(y2-y1)/2)
    if r <= 0:
        return canvas.create_rectangle(x1,y1,x2,y2,**kwargs)
    return canvas.create_polygon(x1+r,y1,x2-r,y1,x2,y1,x2,y1+r,x2,y2-r,
                                 x2,y2,x2-r,y2,x1+r,y2,x1,y2,x1,y2-r,
                                 x1,y1+r,x1,y1, smooth=True,splinesteps=16,**kwargs)
