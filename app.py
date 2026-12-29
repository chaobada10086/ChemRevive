import sys
import os
import tempfile
import winreg
from pathlib import Path
import pythoncom
import win32com.client
from PySide6.QtCore import Qt, QThread, Signal, QPropertyAnimation, QSize, QUrl
from PySide6.QtWidgets import (QApplication,QDialog,QWidget,QLabel,QPushButton,QVBoxLayout,QHBoxLayout,
    QTableWidget,QTableWidgetItem,QHeaderView,QAbstractItemView,QCheckBox,QProgressBar,
    QFileDialog,QMessageBox,QComboBox,QStackedWidget,QGraphicsOpacityEffect)
from PySide6.QtGui import QIcon,QPixmap,QPainter,QDesktopServices
from PySide6.QtSvg import QSvgRenderer
from office import Package, states
from offline import offline
from word_edit import Bridge

apps = ['ChemDraw_x64.Application','ChemDraw.Application']


def registered():
    for name in apps:
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT,name+'\\CLSID'):
                return True
        except OSError:
            pass
    return False


def convert(cdx):
    error = ''
    for name in apps:
        try:
            app = win32com.client.Dispatch(name)
            break
        except Exception as exc:
            error = str(exc)
    else:
        raise RuntimeError(error)
    dest = cdx.with_suffix('.cdxml')
    with tempfile.TemporaryDirectory(dir=cdx.parent) as folder:
        tmp = Path(folder)/dest.name
        doc = app.Documents.Open(str(cdx))
        try:
            doc.SaveAs(str(tmp),'chemical/x-cdxml')
        finally:
            doc.Close()
        if tmp.stat().st_size == 0:
            raise ValueError('CDXML 为空')
        os.rename(tmp,dest)


def export(pkg,folder,only,cdxml,errors):
    data = [(n,x) for n,x in enumerate(pkg.items,1) if x.data and (not only or x.state in (1,2))]
    if not data:
        return 0,None
    dest = Path(tempfile.mkdtemp(prefix=pkg.source.stem+'_sources_',dir=folder))
    for n,x in data:
        file = dest/f'{n:03d}_{Path(x.part).stem}.cdx'
        file.write_bytes(x.data)
        if cdxml:
            try:
                (convert if cdxml==2 else offline)(file)
            except Exception as exc:
                errors.append(f'{file.name} 的 CDXML 转换失败，已保留 CDX\n{exc}')
    return len(data),dest


class Worker(QThread):
    progress = Signal(int,str)
    result = Signal(object)
    def __init__(self,paths,mode='scan',out=None,cdx=False,cdxml=False,only=True):
        super().__init__()
        self.paths,self.mode,self.out,self.cdx,self.cdxml,self.only = paths,mode,out,cdx,cdxml,only

    def run(self):
        pythoncom.CoInitialize()
        rows,errors,locations,valid = [],[],[],[]
        fixed = saved = 0
        try:
            for j,path in enumerate(self.paths):
                self.progress.emit(int(100*j/len(self.paths)),f'{j+1} / {len(self.paths)}   {path.name}')
                try:
                    pkg = Package(path)
                    valid.append(path)
                    target = self.out or path.parent
                    dest = target if target.suffix.lower()==path.suffix.lower() and not target.is_dir() else target/(path.stem+'_repaired'+path.suffix)
                    done = False
                    try:
                        if self.mode=='repair':
                            result = pkg.repair(dest)
                            if result:
                                locations.append(result.parent)
                                fixed += sum(x.state in (1,2) for x in pkg.items)
                                done = True
                    finally:
                        for x in pkg.items:
                            rows.append((path,x.location,x.size,x.count,4 if done and x.state in (1,2) else x.state,x.reason))
                        if not pkg.items:
                            rows.append((path,'未发现图片',0,0,3,''))
                    if self.cdx:
                        count,loc = export(pkg,dest.parent,self.only,self.cdxml,errors)
                        saved += count
                        if loc:
                            locations.append(loc if self.mode=='extract' else loc.parent)
                except Exception as exc:
                    errors.append(f'{path.name}\n{exc}')
            self.result.emit((valid,rows,errors,locations,fixed,saved))
        finally:
            pythoncom.CoUninitialize()


def icon(kind):
    drawing = ('<path d="M32 6 55 19V45L32 58 9 45V19Z" fill="#0B9997" stroke="none"/>'
               '<path d="M19 38 30 25 44 35" stroke="white"/><g fill="white" stroke="none">'
               '<circle cx="19" cy="38" r="4"/><circle cx="30" cy="25" r="5"/><circle cx="44" cy="35" r="4"/></g>'
               if kind=='logo' else
               '<path d="M14 23V12Q14 8 18 8H38L50 20V52Q50 56 46 56H18Q14 56 14 52V23M38 9V21H49M32 45V27M24 35L32 27 40 35"/>')
    svg = f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" fill="none" stroke="#0B9997" stroke-linecap="round" stroke-linejoin="round" stroke-width="3">{drawing}</svg>'
    pix = QPixmap(256,256)
    pix.fill(Qt.transparent)
    p = QPainter(pix)
    QSvgRenderer(svg.encode()).render(p)
    p.end()
    return QIcon(pix)


class Window(QWidget):
    def __init__(self):
        super().__init__()
        self.paths,self.busy,self.locations = [],False,[]
        self.setWindowTitle('ChemRevive 1.2.3  ·  化图复生')
        self.setWindowIcon(icon('logo'))
        self.resize(786,572)
        self.setMinimumSize(750,540)
        self.setAcceptDrops(True)
        self.setStyleSheet("""
        QWidget{font:14px 'Microsoft YaHei UI';color:#20334A;background:white}
        QPushButton,QComboBox{border:1px solid #DCE4ED;padding:8px 14px;border-radius:8px;font-weight:500}
        QPushButton:hover,QComboBox:hover{background:#F0FAFA;border-color:#0EA5A4;color:#077E80}
        QPushButton#primary{background:#098C8B;color:white;font-weight:600;border:none;padding:12px 23px}
        QPushButton#primary:hover{background:#067775}
        QPushButton:disabled,QPushButton#primary:disabled{color:#7E94A4;background:#EDF2F6}
        QCheckBox{spacing:7px;font-size:13px}QCheckBox:disabled{color:#94A3B8}
        QTableWidget{border:1px solid #E5E9F0;border-radius:12px;outline:0}
        QHeaderView::section{background:#F7F9FC;border:none;color:#52677E;padding:10px;font-size:13px}
        QProgressBar{background:#EDF2F7;border:none;border-radius:2px}
        QProgressBar::chunk{background:#0EA5A4;border-radius:2px}
        """)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(29,24,29,24)
        layout.setSpacing(15)
        def line():
            row = QHBoxLayout()
            row.setSpacing(10)
            layout.addLayout(row)
            return row
        def button(row,title,action):
            b = QPushButton(title)
            b.clicked.connect(action)
            row.addWidget(b)
            return b
        top = line()
        logo = QLabel()
        logo.setPixmap(icon('logo').pixmap(53,53))
        top.addWidget(logo)
        title = QVBoxLayout()
        title.setSpacing(2)
        title.addWidget(QLabel('<span style="font:700 24px Segoe UI">ChemRevive</span>　<span style="color:#087D7C">化图复生</span>'))
        title.addWidget(QLabel('<span style="color:#60738A;font-size:13px">Word / PPT 化学结构图 OLE 无损修复工具</span>'))
        top.addLayout(title)
        top.addStretch()
        button(top,'关于',self.show_about)
        self.clear = button(top,'清空',self.reset)
        self.add = button(top,'＋ 添加文件',self.choose)
        self.stack = QStackedWidget()
        layout.addWidget(self.stack,1)
        self.drop = QPushButton()
        self.drop.clicked.connect(self.choose)
        self.drop.setCursor(Qt.PointingHandCursor)
        center = QVBoxLayout(self.drop)
        center.setSpacing(12)
        center.addStretch()
        for i,t in enumerate(['','将 Word 或 PowerPoint 文件拖到这里','点击选择文件　·　支持批量添加 .docx 和 .pptx']):
            lab = QLabel(t)
            lab.setAttribute(Qt.WA_TransparentForMouseEvents)
            lab.setAlignment(Qt.AlignCenter)
            lab.setStyleSheet('background:transparent;'+('font-size:18px;font-weight:600' if i==1 else 'color:#637891'))
            if i==0:
                lab.setPixmap(icon('upload').pixmap(57,57))
            center.addWidget(lab)
        center.addStretch()
        self.stack.addWidget(self.drop)
        self.table = QTableWidget(0,5)
        self.stack.addWidget(self.table)
        self.table.setHorizontalHeaderLabels(['文件名','位置','预览大小','CDX 对象数','检测状态'])
        self.table.verticalHeader().hide()
        self.table.verticalHeader().setDefaultSectionSize(44)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setShowGrid(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.horizontalHeader().setSectionResizeMode(0,QHeaderView.Stretch)
        for i,w in enumerate([145,100,105,115],1):
            self.table.setColumnWidth(i,w)
        self.effect = QGraphicsOpacityEffect(self.stack)
        self.stack.setGraphicsEffect(self.effect)
        self.anim = QPropertyAnimation(self.effect,b'opacity')
        self.anim.setDuration(280)
        self.anim.setStartValue(.62)
        self.anim.setEndValue(1.)
        self.highlight(False)
        assist = line()
        self.helper = QCheckBox("Word 双击助手")
        self.helper.setToolTip("仅在本程序运行期间，响应已打开 Word 文档中的 ChemDraw 嵌入对象双击。可最小化本窗口。")
        assist.addWidget(self.helper)
        self.connection = QLabel("关闭")
        self.connection.setStyleSheet("color:#087D7C;font-size:13px")
        assist.addWidget(self.connection,1)
        self.bridge = Bridge()
        self.bridge.status.connect(self.bridge_status)
        self.bridge.finished.connect(self.bridge_finished)
        self.helper.toggled.connect(self.toggle_helper)
        self.helper.setChecked(registered())
        mid = line()
        self.status = QLabel()
        self.status.setStyleSheet('color:#52677E;font-size:13px')
        mid.addWidget(self.status,1)
        self.open = button(mid,'打开所在文件夹',self.show_folder)
        self.bar = QProgressBar()
        self.bar.setFixedHeight(4)
        self.bar.setTextVisible(False)
        layout.addWidget(self.bar)
        opts = line()
        self.cdx = QCheckBox('同时导出 .cdx 源文件')
        self.cdxml = QCheckBox('同时导出 .cdxml')
        self.engine = QComboBox()
        self.engine.addItem('离线整图')
        if registered():
            self.engine.addItem('ChemDraw 原生')
        self.engine.setToolTip('按整页转换，包括多箭头、文字和无原子图。请核对特殊标注，原始 CDX 始终保留。')
        self.engine.setEnabled(False)
        self.cdxml.toggled.connect(self.engine.setEnabled)
        self.cdxml.toggled.connect(lambda b:self.cdx.setChecked(True) if b else None)
        self.cdx.toggled.connect(lambda b:self.cdxml.setChecked(False) if not b else None)
        opts.addWidget(self.cdx)
        opts.addWidget(self.cdxml)
        opts.addWidget(self.engine)
        opts.addStretch()
        self.scope = QComboBox()
        self.scope.addItems(['仅受损图','全部源文件'])
        opts.addWidget(self.scope)
        bottom = line()
        self.output = button(bottom,'导出至原目录  ▾',self.destination)
        bottom.addStretch()
        self.extract = button(bottom,'仅提取源文件',lambda:self.start('extract'))
        self.repair = button(bottom,'一键修复并导出',lambda:self.start('repair'))
        self.repair.setObjectName('primary')
        self.reset()

    def show_about(self):
        dialog = QDialog(self)
        dialog.setWindowTitle('关于 ChemRevive')
        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(26, 22, 26, 22)
        layout.setSpacing(14)
        heading = QHBoxLayout()
        logo = QLabel()
        logo.setPixmap(self.windowIcon().pixmap(48, 48))
        heading.addWidget(logo)
        heading.addWidget(QLabel('<b style="font-size:21px">ChemRevive</b>　1.2.3<br>化图复生 · Word / PPT 化学结构图修复'))
        heading.addStretch()
        layout.addLayout(heading)

        def link(text, path):
            return f'<a style="color:#087D7C" href="https://github.com/chaobada10086{path}">{text}</a>'

        author = QLabel('作者　' + link('chaobada (@chaobada10086)', '') +
                        '　 · 　' + link('项目源码', '/ChemRevive') + '　 · 　GPLv3')
        author.setOpenExternalLinks(True)
        layout.addWidget(author)
        feature = QLabel('<b style="font-size:16px;color:#087D7C">MoleculeStudio</b><br>'
                         '<b>为 AI 时代而生的有机化学绘图工具</b><br><br>'
                         '接入你的 AI 服务，一句话就能让助手画出分子、标上名称。'
                         '文献里的结构图也能变成可编辑的原子和化学键，复杂分子不必从头画。')
        feature.setStyleSheet('background:#EFF9F8;border-radius:10px;padding:16px')
        feature.setWordWrap(True)
        feature.setMinimumWidth(450)
        layout.addWidget(feature)

        store_url = 'https://apps.microsoft.com/detail/9nc68npqh23x'
        store = QPushButton('点击前往微软商店下载 MoleculeStudio ↗')
        store.setObjectName('primary')
        store.setToolTip(store_url)
        store.setAutoDefault(False)

        def open_store():
            if not QDesktopServices.openUrl(QUrl(store_url)):
                QMessageBox.information(dialog, '打开微软商店', '请复制链接到浏览器打开：\n' + store_url)

        store.clicked.connect(open_store)
        layout.addWidget(store)
        downloads = QLabel(f'<a style="color:#087D7C" href="{store_url}">{store_url}</a>'
                           '　·　' + link('GitHub 下载 ↗', '/MoleculeStudio/releases/latest'))
        downloads.setTextInteractionFlags(Qt.TextBrowserInteraction)
        downloads.setOpenExternalLinks(True)
        downloads.setAlignment(Qt.AlignCenter)
        layout.addWidget(downloads)
        close = QPushButton('关闭')
        close.setDefault(True)
        close.clicked.connect(dialog.accept)
        layout.addWidget(close, alignment=Qt.AlignRight)
        dialog.exec()

    def reset(self):
        self.paths,self.out = [],None
        self.output.setText('导出至原目录  ▾')
        self.output.setToolTip('')
        self.stack.setCurrentIndex(0)
        self.open.hide()
        self.clear.hide()
        self.extract.setEnabled(False)
        self.repair.setEnabled(False)
        self.bar.setRange(0,100)
        self.bar.setValue(0)
        self.status.setText('只读检测原件，修复结果另存为新文件。')

    def highlight(self,on):
        self.drop.setStyleSheet('QPushButton{border:2px dashed '+('#0EA5A4;background:#E3F7F6' if on else '#C5D7E2;background:#F7F9FC')+';border-radius:12px} QPushButton:hover{border-color:#0EA5A4;background:#F0FAFA}')
        self.table.setStyleSheet('QTableWidget{border:2px dashed #0EA5A4}' if on else '')
        self.anim.start()

    def dragEnterEvent(self,event):
        if not self.busy and event.mimeData().hasUrls():
            event.acceptProposedAction()
            self.highlight(True)

    def dragLeaveEvent(self,event):
        self.highlight(False)

    def dropEvent(self,event):
        self.highlight(False)
        event.acceptProposedAction()
        self.include([u.toLocalFile() for u in event.mimeData().urls()])

    def choose(self):
        self.include(QFileDialog.getOpenFileNames(self,'选择文档','','Office (*.docx *.pptx)')[0])

    def include(self,files):
        new = [Path(x) for x in files if Path(x).suffix.lower() in ('.docx','.pptx')]
        if new:
            self.paths = list(dict.fromkeys(self.paths+new))
            if len(self.paths)>1 and self.out and not self.out.is_dir():
                self.setout(None)
            self.start('scan')

    def setout(self,out):
        self.out = out
        self.output.setText('自定义路径  ▾' if out else '导出至原目录  ▾')
        self.output.setToolTip(str(out or '原目录'))

    def destination(self):
        from PySide6.QtWidgets import QMenu
        menu = QMenu(self)
        menu.addAction('原文件所在目录',lambda:self.setout(None))
        def folder():
            path = QFileDialog.getExistingDirectory(self,'选择输出文件夹')
            if path:
                self.setout(Path(path))
        menu.addAction('选择文件夹…',folder)
        if len(self.paths)==1:
            p = self.paths[0]
            def save():
                path = QFileDialog.getSaveFileName(self,'另存修复副本',str(p.with_stem(p.stem+'_repaired')),
                    f'Office (*{p.suffix})',options=QFileDialog.DontConfirmOverwrite)[0]
                if path:
                    self.setout(Path(path).with_suffix(p.suffix))
            menu.addAction('自定义修复文件名…',save)
        menu.exec(self.output.mapToGlobal(self.output.rect().topLeft()))

    def show_folder(self):
        from PySide6.QtWidgets import QMenu
        if len(self.locations)==1:
            os.startfile(self.locations[0])
        else:
            menu = QMenu(self)
            for loc in self.locations:
                menu.addAction(str(loc),lambda checked=False,p=loc:os.startfile(p))
            menu.exec(self.open.mapToGlobal(self.open.rect().topLeft()))

    def start(self,mode):
        self.busy = True
        self.open.hide()
        self.setEnabled(False)
        self.bar.setRange(0,0)
        self.thread = Worker(self.paths,mode,self.out,mode=='extract' or self.cdx.isChecked(),
                             (1+self.engine.currentIndex()) if self.cdxml.isChecked() else 0,self.scope.currentIndex()==0)
        self.thread.progress.connect(self.progress)
        self.thread.result.connect(self.finish)
        self.thread.start()

    def progress(self,n,msg):
        self.status.setText(self.fontMetrics().elidedText(msg,Qt.ElideMiddle,480))
        if n:
            self.bar.setRange(0,100)
            self.bar.setValue(n)

    def finish(self,result):
        self.thread.wait()
        self.busy = False
        self.setEnabled(True)
        self.paths,rows,errors,locations,fixed,saved = result
        self.locations = list(dict.fromkeys(locations))
        self.open.setVisible(bool(locations))
        self.bar.setRange(0,100)
        self.bar.setValue(100)
        self.stack.setCurrentIndex(int(bool(self.paths)))
        self.clear.setVisible(bool(self.paths))
        self.table.setRowCount(len(rows))
        for i,(p,loc,size,count,state,reason) in enumerate(rows):
            for j,t in enumerate([p.name,loc,f'{size/1024:.1f} KB' if size else '—',str(count) if state!=3 else '—']):
                cell = QTableWidgetItem(t)
                cell.setToolTip(str(p)+'\n'+reason)
                if j:
                    cell.setTextAlignment(Qt.AlignCenter)
                self.table.setItem(i,j,cell)
            bg,fg = [('DCF7EA','10744E'),('FFE8EA','BE3447'),('FFF2D8','A66206'),('EDF1F5','617286'),('E4EEFF','205CC0')][state]
            lab = QLabel(states[state])
            lab.setToolTip(reason)
            lab.setAlignment(Qt.AlignCenter)
            lab.setStyleSheet(f'background:#{bg};color:#{fg};border-radius:12px;margin:9px 10px;font-size:13px')
            self.table.setCellWidget(i,4,lab)
        n = sum(row[4] in (1,2,4) for row in rows)
        self.extract.setEnabled(any(row[4]!=3 for row in rows))
        self.repair.setEnabled(n>0)
        self.status.setText(f'{len(self.paths)} 个文件　·　'+(f'可修复 {n} 张' if self.thread.mode=='scan' else f'已修复 {fixed} 张　·　已提取 {saved} 份 CDX')+(f'　·　{len(errors)} 项异常' if errors else ''))
        self.anim.start()
        if errors:
            QMessageBox.warning(self,'处理提示','\n\n'.join(errors))

    def bridge_status(self,text):
        if self.helper.isChecked():
            self.connection.setText(self.fontMetrics().elidedText(text,Qt.ElideRight,405))
            self.connection.setToolTip(text)

    def bridge_finished(self):
        self.helper.setEnabled(True)
        self.connection.setText("已关闭")

    def toggle_helper(self,on):
        if on:
            self.connection.setText("正在连接 Word…")
            self.bridge.start()
        else:
            self.helper.setEnabled(False)
            self.connection.setText("正在断开…")
            self.bridge.requestInterruption()

    def closeEvent(self,event):
        if self.busy:
            event.ignore()
        elif self.bridge.isRunning():
            self.bridge.requestInterruption()
            if not self.bridge.wait(300):
                event.ignore()
                self.bridge.finished.connect(self.close)


if __name__=='__main__':
    if len(sys.argv)>=3 and sys.argv[1]=='--offline-cdxml':
        for arg in sys.argv[2:]:
            offline(Path(arg))
        sys.exit(0)
    app = QApplication(sys.argv)
    window = Window()
    window.show()
    window.include(sys.argv[1:])
    sys.exit(app.exec())
