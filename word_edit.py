"""Session-only Word event subscription, no macros or registry edits."""
import time
import pythoncom
import pywintypes
import win32com.client as com
from win32com.client.connect import SimpleConnection
from PySide6.QtCore import QThread,Signal

IID = pywintypes.IID('{00020A01-0000-0000-C000-000000000046}')


class Events:
    def _query_interface_(self,iid):
        if iid == IID:
            from win32com.server.util import wrap
            return wrap(self)

    _public_methods_ = []
    _dispid_to_func_ = {14:'double'}
    _reg_policy_spec_ = 'win32com.server.policy.EventHandlerPolicy'

    def __init__(self,worker):
        self.worker = worker
        self.pending = None

    def double(self,sel,cancel):
        try:
            sel = com.Dispatch(sel)
            if cancel or sel.InlineShapes.Count != 1:
                return cancel
            shape = sel.InlineShapes(1)
            if shape.Type != 1 or shape.OLEFormat.ProgID.lower() not in (
                    'chemdraw.document.6.0','chemdraw_x64.document.6.0'):
                return cancel
            if not str(sel.Document.Name).lower().endswith(".docx") or sel.Document.ReadOnly:
                return cancel
            self.pending = shape
            self.worker.status.emit('正在调用 ChemDraw 编辑…')
            return True
        except Exception as e:
            self.worker.status.emit(str(e)[:65])
            return cancel


class Bridge(QThread):
    status = Signal(str)

    def run(self):
        pythoncom.CoInitialize()
        links = {}
        check = 0
        try:
            while not self.isInterruptionRequested():
                pythoncom.PumpWaitingMessages()
                for conn,event in list(links.values()):
                    if event.pending is not None:
                        obj,event.pending = event.pending,None
                        try:
                            obj.OLEFormat.DoVerb(0)
                            self.status.emit('已调用 ChemDraw 编辑')
                        except Exception as e:
                            self.status.emit('调用失败 '+str(e)[:58])
                        finally:
                            obj = None
                if time.monotonic() >= check:
                    check = time.monotonic()+2
                    try:
                        rot = pythoncom.GetRunningObjectTable()
                        ctx = pythoncom.CreateBindCtx(0)
                        active = set()
                        for m in rot:
                            try:
                                name = m.GetDisplayName(ctx,None)
                                if not name.lower().endswith('.docx'):
                                    continue
                                doc = com.Dispatch(rot.GetObject(m).QueryInterface(pythoncom.IID_IDispatch))
                                app = doc.Application
                                if app.Name != 'Microsoft Word' or not app.Visible:
                                    continue
                                key = int(app.Windows(1).Hwnd)
                                active.add(key)
                                if key not in links:
                                    event = Events(self)
                                    links[key] = (SimpleConnection(app,event,IID),event)
                                    self.status.emit('Word 双击助手已连接')
                            except Exception:
                                continue
                        for key in set(links)-active:
                            try:
                                links.pop(key)[0].Disconnect()
                            except Exception:
                                pass
                        if not links:
                            self.status.emit('等待打开 Word 文档…')
                    except Exception:
                        pass
                self.msleep(30)
        finally:
            for conn,event in links.values():
                try:
                    conn.Disconnect()
                except Exception:
                    pass
            links.clear()
            pythoncom.CoUninitialize()



