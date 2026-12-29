"""Full production-window UI regression, using synthetic data and mocked True API."""
import os
import runpy
import sys
import time
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch


def _capture(root,path):
    """Optional Windows visual artifact from a real Tk window, not a mockup."""
    import ctypes
    from ctypes import wintypes
    import win32gui,win32ui
    hwnd=win32gui.GetAncestor(root.winfo_id(),2)
    a,b,c,d=win32gui.GetWindowRect(hwnd)
    width,height=c-a,d-b
    hdc=win32gui.GetWindowDC(hwnd)
    dc=win32ui.CreateDCFromHandle(hdc)
    mem=dc.CreateCompatibleDC()
    bmp=win32ui.CreateBitmap()
    bmp.CreateCompatibleBitmap(dc,width,height)
    old=mem.SelectObject(bmp)
    try:
        fn=ctypes.windll.user32.PrintWindow
        fn.argtypes=(wintypes.HWND,wintypes.HDC,wintypes.UINT)
        if not fn(hwnd,mem.GetSafeHdc(),2):
            import win32con
            mem.BitBlt((0,0),(width,height),dc,(0,0),win32con.SRCCOPY)
        raw=bmp.GetBitmapBits(True)
        if len(set(raw))<16:
            raise RuntimeError('preview capture is blank')
        bmp.SaveBitmapFile(mem,str(path))
    finally:
        if old is not None:
            mem.SelectObject(old)
        win32gui.DeleteObject(bmp.GetHandle())
        mem.DeleteDC()
        dc.DeleteDC()
        win32gui.ReleaseDC(hwnd,hdc)


@unittest.skipUnless(sys.platform=='win32' or os.environ.get('DISPLAY'),'Tk display required')
class Fluent25(unittest.TestCase):
    def test_full_design_history_and_resize(self):
        import tkinter as tk
        from tkinter import ttk
        from fluent_ui import BASE,ROW,Progress
        from gismt_history_table import HistoryTable,HEADERS
        from test_gismt_bridge import KI1,KI2,item,make_reader,Resp
        from test_shipments import document,movement
        from urllib.parse import urlsplit,unquote
        reader,http=make_reader({KI1:item(KI1,status='RETIRED'),KI2:item(KI2)})
        old_post,old_get=http.post,http.get
        http.close=lambda:None
        events=[dict(cis=KI1,status='EMITTED',timestamp='2026-11-01T10:00:00Z',ownerName='ООО Демо'),
                dict(cis=KI1,status='INTRODUCED',timestamp='2026-11-05T10:00:00Z',ownerName='ООО Демо'),
                movement(KI1,'demo1',12,status='INTRODUCED',turnoverType='SELLING'),
                movement(KI1,'demo2',18,status='INTRODUCED',turnoverType='SELLING')]
        docs={'demo1':document(KI1,number='001234'), 'demo2':document(KI1,number='005678')}
        docs['demo1']['body']['sellerInfo']['name']='ООО Демо'
        docs['demo1']['body']['buyerInfo']['name']='ООО Альфа'
        docs['demo2']['body']['sellerInfo']['name']='ООО Альфа'
        docs['demo2']['body']['buyerInfo']['name']='ООО Бета'
        def post(url,**kw):
            if url.endswith("/history/list"):
                return Resp({"cisAggregation":[]})
            if url.endswith('/history'):
                return Resp(events if kw['params']['cis']==KI1 else [])
            return old_post(url,**kw)
        def get(url,**kw):
            if '/doc/' in url:
                key=unquote(urlsplit(url).path.split('/')[-2])
                return Resp([{'number':key,**docs[key]}])
            return old_get(url,**kw)
        http.post,http.get=post,get
        program=runpy.run_path(str(Path(__file__).resolve().parents[1]/'UPDCHZ.pyw'))
        window=program['window']
        # Skip desktop shortcut creation, but restore the actual app icon.
        def setup(root):
            if sys.platform=='win32':
                root.iconbitmap(str(Path(__file__).resolve().parents[1]/'upd.ico'))
        window.__globals__['setup_windows']=setup
        RealTk=tk.Tk
        test=self
        def walk(parent):
            for child in parent.winfo_children():
                yield child
                yield from walk(child)
        roots=[]
        class TestWindow(RealTk):
            def __init__(root,*args,**kwargs):
                super().__init__(*args,**kwargs)
                roots.append(root)

            def mainloop(root,*args):
                def until(predicate):
                    end=time.monotonic()+10
                    while not predicate():
                        root.update()
                        time.sleep(.025)
                        test.assertLess(time.monotonic(),end)
                try:
                    root.geometry(f'940x{min(830,root.maxsize()[1])}+0+0')
                    root.update()
                    from app_identity import Splash, AUTHOR, EMAIL, TELEGRAM
                    splash=next(w for w in root.winfo_children() if isinstance(w,Splash))
                    test.assertIsNone(splash.grab_current())
                    test.assertEqual(splash._duration,3)
                    next(w for w in walk(splash) if isinstance(w,ttk.Button) and w.cget('text')=='Продолжить').invoke()
                    test.assertFalse(splash.winfo_exists())
                    items=list(walk(root))
                    buttons={w.cget('text'):w for w in items if isinstance(w,ttk.Button)}
                    test.assertIn('Выбрать УПД / ZIP',buttons)
                    test.assertIn('Коды из УПД ↓',buttons)
                    test.assertIn('Найти УКЭП',buttons)
                    buttons['ⓘ  О программе'].invoke()
                    about=root._upd_about
                    labels=[str(w.cget('text')) for w in walk(about) if isinstance(w,(ttk.Label,ttk.Button))]
                    test.assertIn(AUTHOR,labels)
                    test.assertIn(EMAIL,labels)
                    test.assertIn(TELEGRAM,labels)
                    test.assertIn('l3ol34jk/UPDCHZ',labels)
                    next(w for w in walk(about) if isinstance(w,ttk.Button) and w.cget('text')=='Закрыть').invoke()
                    test.assertFalse(about.winfo_exists())
                    test.assertEqual(root.cget('background'),BASE)
                    test.assertGreaterEqual(sum(isinstance(w,ttk.Frame) and w.cget('style')=='Card.TFrame' for w in items),3)
                    style=ttk.Style(root)
                    test.assertEqual(style.layout('Green.TButton')[0][0],'UPDRoundGreen')
                    combo=next(w for w in items if isinstance(w,ttk.Combobox))
                    until(lambda:combo.current()==0)
                    inn=next(w for w in items if type(w) is ttk.Entry)
                    inn.insert(0,reader.auth.inn)
                    entry=next(w for w in items if isinstance(w,tk.Text) and str(w.cget('state'))=='normal')
                    entry.insert('1.0',KI1+'\n'+KI2)
                    root.update()
                    buttons['Проверить коды'].invoke()
                    until(lambda:buttons['Сохранить в Excel'].instate(['!disabled']))
                    buttons['История движения КИЗ'].invoke()
                    table=next(w for w in items if isinstance(w,HistoryTable))
                    until(lambda:len(table.rows)==4)
                    try:
                        until(lambda:len(table.row_bounds)==4)
                    except AssertionError:
                        panes_now=next(w for w in items if isinstance(w,tk.PanedWindow))
                        print('HISTORY LAYOUT EARLY',root.winfo_geometry(),root.minsize(),root.maxsize(),
                              panes_now.winfo_height(),panes_now.sash_coord(0),
                              [(p,panes_now.panecget(p,'minsize'),root.nametowidget(p).winfo_height())
                               for p in panes_now.panes()],
                              table.winfo_geometry(),table.canvas.winfo_geometry())
                        raise
                    root.update_idletasks()
                    test.assertEqual([r.number for r in table.rows],['—','—','001234','005678'])
                    from history_status import CurrentStatus
                    banner=next(w for w in items if isinstance(w,CurrentStatus))
                    test.assertIn('Выбыл из оборота',banner.state.cget('text'))
                    test.assertIn('не отражает текущий статус',banner.notice.cget('text'))
                    test.assertEqual(banner.state.cget('background'),'#FDE1DE')
                    try:
                        until(lambda:table.canvas.winfo_height()>=30)
                    except AssertionError:
                        panes_now=next(w for w in items if isinstance(w,tk.PanedWindow))
                        print('HISTORY LAYOUT',root.winfo_geometry(),root.minsize(),
                              panes_now.winfo_height(),panes_now.sash_coord(0),
                              [(p,panes_now.panecget(p,'minsize'),root.nametowidget(p).winfo_height())
                               for p in panes_now.panes()],
                              banner.winfo_reqheight(),banner.winfo_height(),
                              table.winfo_height(),table.canvas.winfo_height())
                        raise
                    test.assertEqual(buttons['История движения КИЗ'].cget('style'),'Selected.Tab.TButton')
                    test.assertEqual(buttons['Статусы КИЗ / КИТУ'].cget('style'),'Tab.TButton')
                    test.assertEqual(next(w for w in items if isinstance(w,Progress)).value,100)
                    test.assertGreaterEqual(table.canvas.winfo_height(),30)
                    test.assertLessEqual(root.winfo_height(),root.maxsize()[1])
                    for action in ('Проверить коды','Сохранить в Excel'):
                        control=buttons[action]
                        test.assertLessEqual(control.winfo_rooty()+control.winfo_height(),root.winfo_rooty()+root.winfo_height())
                    test.assertEqual(tuple(table.header.itemcget(i,'text') for i in table.header.find_all()
                                           if table.header.type(i)=='text'),HEADERS)
                    test.assertTrue(any(table.canvas.type(i)=='rectangle' and table.canvas.itemcget(i,'fill')==ROW
                                        for i in table.canvas.find_all()))
                    test.assertLess(buttons['История движения КИЗ'].winfo_rooty(),table.header.winfo_rooty())
                    for key in ('Найти УКЭП','Очистить','Журнал','Проверить коды','Сохранить в Excel'):
                        test.assertTrue(buttons[key].winfo_ismapped(),key)
                    preview=os.getenv('UPDCHZ_UI_PREVIEW')
                    if preview and sys.platform=='win32':
                        try:
                            _capture(root,Path(preview))
                        except Exception as exc:
                            print('Optional Windows preview unavailable:',type(exc).__name__,exc)
                    root.geometry('700x640+0+0')
                    root.update()
                    for key in ('Найти УКЭП','Журнал','Проверить коды','Сохранить в Excel'):
                        test.assertTrue(buttons[key].winfo_ismapped(),key)
                    # Preserve active history data and existing ability to resize.
                    test.assertEqual(len(table.rows),4)
                    paned=next(w for w in items if isinstance(w,tk.PanedWindow))
                    test.assertEqual(len(paned.panes()),2)
                    buttons['Статусы КИЗ / КИТУ'].invoke()
                    root.update()
                    test.assertEqual(buttons['Статусы КИЗ / КИТУ'].cget('style'),'Selected.Tab.TButton')
                    until(lambda:entry.winfo_ismapped() and entry.winfo_height()>10)
                    test.assertTrue(buttons['Сохранить в Excel'].instate(['!disabled']))
                    from status_panel import StatusPanel
                    status_panel=next(w for w in items if isinstance(w,StatusPanel))
                    until(lambda:status_panel.winfo_height()>=status_panel.winfo_reqheight())
                    test.assertEqual(paned.cget('opaqueresize'),0)
                    # Try to squeeze the status panel below its minimum.
                    x,y=paned.sash_coord(0)
                    paned.sash_place(0,x,paned.winfo_height()-5)
                    root.update()
                    for first,second in zip(status_panel.names,status_panel.names[1:]):
                        test.assertLessEqual(first.winfo_rooty()+first.winfo_height(),second.winfo_rooty())
                    for label in status_panel.counts:
                        test.assertLessEqual(label.winfo_rooty()+label.winfo_height(),
                                             status_panel.winfo_rooty()+status_panel.winfo_height())
                    # 2.7: same window, one switching button and exact state retention.
                    test.assertIn('Сравнение КМ',buttons)
                    test.assertNotIn('Выгрузить всю папку',buttons)
                    original=entry.get('1.0','end-1c')
                    buttons['Сравнение КМ'].invoke()
                    root.update()
                    from comparison_ui import ComparisonPanel
                    view=next(w for w in walk(root) if isinstance(w,ComparisonPanel))
                    test.assertTrue(view.winfo_ismapped())
                    test.assertFalse(entry.winfo_ismapped())
                    test.assertEqual(buttons['Сравнение КМ'].cget('text'),'← Назад')
                    test.assertEqual(sum(isinstance(w,ttk.Button) and w.cget('text')=='← Назад' for w in walk(root)),1)
                    # Preview is bounded even when the real input is much larger.
                    from comparison import from_text
                    view.work(lambda:view.sides[0].merge(from_text(
                        '\n'.join('010123456789012821DEMO%06d'%i for i in range(10000)))),
                        lambda _:view._loaded(0),'Тест загрузки')
                    ticks=[]
                    root.after(5,lambda:ticks.append(True))
                    until(lambda:not view.busy)
                    until(lambda:bool(ticks))
                    test.assertEqual(len(view.sides[0].codes),10000)
                    test.assertLessEqual(int(view.editors[0].index('end-1c').split('.')[0]),view.PREVIEW+1)
                    view.clear(0)
                    # Exercise both clipboard and multi-sheet file import with
                    # the actual main thread; never use a real code or certificate.
                    from openpyxl import Workbook,load_workbook
                    from tempfile import TemporaryDirectory
                    with TemporaryDirectory() as work:
                        path=Path(work)/'demo.xlsx'
                        wb=Workbook()
                        wb.active.title='DEMO-1'
                        wb.active.append(['КИЗ'])
                        wb.active.append([KI1])
                        sheet=wb.create_sheet('DEMO-2')
                        sheet.append(['КИЗ']);sheet.append([KI2]);wb.save(path);wb.close()
                        view.import_files(0,{str(path):['DEMO-1','DEMO-2']})
                        until(lambda:not view.busy)
                        root.clipboard_clear()
                        root.clipboard_append(KI1+'\n010123456789012821DEMO-OTHER')
                        view.paste(1)
                        until(lambda:not view.busy)
                        view.run()
                        until(lambda:not view.busy)
                        test.assertEqual([m.cget('text') for m in view.metrics],['1','1','1'])
                        test.assertTrue(view.save_button.instate(['!disabled']))
                        for control in (view.run_button,view.save_button):
                            test.assertTrue(control.winfo_ismapped())
                            test.assertLessEqual(control.winfo_rooty()+control.winfo_height(),
                                                 root.winfo_rooty()+root.winfo_height())
                        output=Path(work)/'compare.xlsx'
                        with patch('comparison_ui.filedialog.asksaveasfilename',return_value=str(output)):
                            view.save()
                            until(lambda:not view.busy)
                        wb=load_workbook(output);test.assertEqual(wb.active.max_row,6);wb.close()
                        preview=os.getenv('UPDCHZ_COMPARE_PREVIEW')
                        if preview and sys.platform=='win32':
                            try:
                                _capture(root,Path(preview))
                            except Exception as exc:
                                print('Optional comparison preview unavailable:',type(exc).__name__,exc)
                    buttons['Сравнение КМ'].invoke()
                    until(lambda:entry.winfo_ismapped() and entry.winfo_height()>10)
                    test.assertEqual(entry.get('1.0','end-1c'),original)
                    test.assertTrue(buttons['Сохранить в Excel'].instate(['!disabled']))
                    buttons['Сравнение КМ'].invoke()
                    root.update()
                    test.assertEqual(len(view.sides[0].codes),2)
                    test.assertTrue(view.save_button.instate(['!disabled']))
                finally:
                    root.update_idletasks()
                    root.destroy()
                    roots.remove(root)
        with TemporaryDirectory() as d,patch.dict(os.environ,{'LOCALAPPDATA':d,'USERPROFILE':d}), \
                patch('gismt_tk.list_certificates',return_value=[dict(thumbprint='DEMO',subject='ООО Демо')]), \
                patch('gismt_tk.AuthSession',return_value=reader.auth),patch('tkinter.Tk',TestWindow):
            try:
                window()
            finally:
                for root in roots:
                    root.destroy()
