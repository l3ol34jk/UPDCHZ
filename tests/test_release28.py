"""Public tests use random or synthetic passwords, never the owner's password."""
import base64
import os
from pathlib import Path
import sys
import tempfile
import time
import unittest
from unittest.mock import patch
from activation import (Activation, DPAPI, make_record, check_password,
                        read_record, provision_exe, windows_activation)


class FakeProtector:
    def protect(self, data):
        return b'test:'+data
    def unprotect(self, data):
        if not data.startswith(b'test:'):
            raise ValueError('bad test record')
        return data[5:]


class Activation28(unittest.TestCase):
    def test_password_and_record(self):
        record=make_record('demo-only')
        self.assertNotEqual(record,make_record('demo-only'))
        self.assertTrue(check_password('demo-only',record))
        for bad in ('', 'DEMO-ONLY', 'wrong', 'x'*129):
            self.assertFalse(check_password(bad,record))
        self.assertNotIn(b'demo-only',record)

    def test_provision_and_persistence(self):
        with tempfile.TemporaryDirectory() as work:
            exe=Path(work)/'demo.exe'
            template=b'MZ'+os.urandom(100)
            exe.write_bytes(template)
            with self.assertRaises((ValueError,OSError)):
                read_record(exe)
            record=provision_exe(exe,'demo-only')
            self.assertEqual(read_record(exe),record)
            self.assertTrue(exe.read_bytes().startswith(template))
            with self.assertRaises(ValueError):
                provision_exe(exe,'demo-only')
            path=Path(work)/'local'/'activation.bin'
            make=lambda machine=b'PC1', rec=record:Activation(rec,path,machine,FakeProtector())
            a=make()
            self.assertFalse(a.active())
            self.assertFalse(a.activate('wrong'))
            self.assertFalse(path.exists())
            self.assertTrue(a.activate('demo-only'))
            self.assertTrue(make().active())
            self.assertFalse(make(b'PC2').active())
            self.assertFalse(make(rec=make_record('demo-only')).active())
            self.assertNotIn(b'demo-only',path.read_bytes())
            path.write_bytes(b'corrupted')
            self.assertFalse(make().active())

    @unittest.skipUnless(sys.platform=='win32','Windows DPAPI required')
    def test_real_dpapi(self):
        with tempfile.TemporaryDirectory() as work:
            exe=Path(work)/'demo.exe'
            exe.write_bytes(b'MZ'+os.urandom(100))
            provision_exe(exe,'demo-only')
            marker=Path(work)/'marker'
            a=windows_activation(exe,path=marker)
            self.assertFalse(a.active())
            self.assertTrue(a.activate('demo-only'))
            self.assertTrue(windows_activation(exe,path=marker).active())
            self.assertFalse(Activation(a.record,marker,b'another-machine',DPAPI()).active())

    def test_frozen_entrypoint_guards_cli(self):
        import runpy
        program=runpy.run_path(str(Path(__file__).resolve().parents[1]/'UPDCHZ.pyw'))
        with patch.object(sys,'frozen',True,create=True),patch('activation.ensure_activation',return_value=False) as guard:
            with patch.object(sys,'argv',['app.exe','demo-folder']):
                self.assertEqual(program['main'](),1)
        guard.assert_called_once()


@unittest.skipUnless(sys.platform=='win32' or os.environ.get('DISPLAY'),'Tk display required')
class UI28(unittest.TestCase):
    def test_about_animation(self):
        import tkinter as tk
        from fluent_ui import install_fluent
        from app_identity import show_about
        root=tk.Tk()
        try:
            install_fluent(root)
            root.geometry('700x680')
            root.update()
            ico=base64.b64encode((Path(__file__).resolve().parents[1]/'upd.ico').read_bytes()).decode()
            about=show_about(root,ico)
            root.update()
            self.assertIs(show_about(root,ico),about)
            self.assertIsNone(about.grab_current())
            demo=about.demo
            self.assertTrue(demo._running)
            ticks=[]
            root.after(100,lambda:ticks.append(True))
            end=time.monotonic()+7
            while demo._running:
                root.update()
                time.sleep(.025)
                self.assertLess(time.monotonic(),end)
            self.assertTrue(ticks)
            self.assertEqual(demo.message.get(),demo.DONE)
            self.assertIsNone(demo._job)
            out=os.getenv('UPDCHZ_ABOUT_PREVIEW')
            if out and sys.platform=='win32':
                from test_fluent25 import _capture
                _capture(about,Path(out))
            demo.restart()
            self.assertTrue(demo._running)
            about.destroy()
            root.update()
            self.assertIsNone(demo._job)
            other=show_about(root,ico)
            self.assertIsNot(other,about)
            other.destroy()
        finally:
            root.destroy()

    def test_activation_dialog(self):
        import tkinter as tk
        from tkinter import ttk
        from activation_ui import prompt
        ico=base64.b64encode((Path(__file__).resolve().parents[1]/'upd.ico').read_bytes()).decode()
        with tempfile.TemporaryDirectory() as work:
            a=Activation(make_record('demo-only'),Path(work)/'marker',b'PC',FakeProtector())
            real=tk.Tk
            errors=[]
            def walk(parent):
                for child in parent.winfo_children():
                    yield child
                    yield from walk(child)
            class TestTk(real):
                def mainloop(win):
                    widgets=list(walk(win))
                    entry=next(w for w in widgets if isinstance(w,ttk.Entry))
                    submit=next(w for w in widgets if isinstance(w,ttk.Button) and w.cget('text')=='Активировать программу')
                    def attempt(value):
                        entry.delete(0,'end')
                        entry.insert(0,value)
                        submit.invoke()
                    def first():
                        try:
                            self.assertEqual(entry.cget('show'),'•')
                            out=os.getenv('UPDCHZ_ACTIVATION_PREVIEW')
                            if out and sys.platform=='win32':
                                from test_fluent25 import _capture
                                _capture(win,Path(out))
                            attempt('wrong')
                        except Exception as e:
                            errors.append(e);win.quit()
                    def second():
                        try:
                            self.assertFalse(a.active())
                            self.assertTrue(submit.instate(['!disabled']))
                            self.assertEqual(entry.get(),'')
                            attempt('demo-only')
                        except Exception as e:
                            errors.append(e);win.quit()
                    win.after(60,first)
                    win.after(1200,second)
                    timeout=win.after(8000,win.quit)
                    try:
                        super().mainloop()
                    finally:
                        win.after_cancel(timeout)
            with patch('activation_ui.tk.Tk',TestTk):
                self.assertTrue(prompt(a,ico),errors)
            self.assertEqual(errors,[])
            self.assertTrue(a.active())
