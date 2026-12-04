"""Tez Denetçi — ana pencere."""
import json
import os
import re
import traceback
from PySide6.QtCore import Qt, QObject, QThread, Signal, QTimer, QFileSystemWatcher, QMimeData, QUrl, QSize
from PySide6.QtGui import QAction, QActionGroup, QKeySequence, QIcon, QPixmap, QColor, QPainter, QDesktopServices
from PySide6.QtWidgets import (QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QTreeWidget, QTreeWidgetItem, QLineEdit,
                               QCheckBox, QComboBox, QTextBrowser, QPushButton, QDockWidget, QFileDialog, QLabel,
                               QMessageBox, QApplication, QToolBar, QStyle, QSizePolicy, QMenu, QInputDialog,
                               QHeaderView, QDialog, QFormLayout, QDialogButtonBox, QColorDialog, QAbstractItemView)
from .. import __version__, APP_NAME, AUTHOR
from . import model as mdl
from .themes import THEMES, CUSTOM, DEFAULT_THEME, palette_for, colors_for, EDITABLE_ROLES
from .about import AboutDialog, LicenseDialog, res
from . import wordlink
from .state import WorkState, item_key, finding_key, legacy_finding_key, state_path_for
from ..engine import run_audit, finding_keys
from .model import build_items, detail
from ..common import search_fold
from ..rules import LEVELS, skipped_ops
from ..places import place
from .viewer import SourceViewer

LEVEL_COLORS = {'hata': '#b42318', 'uyari': '#c27c0e', 'oneri': '#2f5f8a', 'bilgi': '#8a8f96', 'ok': '#2e6b3f'}
from .model import GROUP_ORDER, G_FN, G_BODY, G_WBIB, G_FILES
FOLLOW_MODES = ['Yalnız burada', 'Word’de de göster', 'Excel’de de göster', 'Word’de ve Excel’de göster']


def dot_icon(color):
    pm = QPixmap(12, 12)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.setBrush(QColor(color))
    p.setPen(Qt.NoPen)
    p.drawEllipse(1, 1, 10, 10)
    p.end()
    return QIcon(pm)


def check_icon():
    pm = QPixmap(12, 12)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    from PySide6.QtGui import QPen
    pen = QPen(QColor('#3f8f5a'))
    pen.setWidthF(2.2)
    p.setPen(pen)
    p.drawLine(2, 6, 5, 9)
    p.drawLine(5, 9, 10, 2)
    p.end()
    return QIcon(pm)


class AuditWorker(QObject):
    finished = Signal(object)
    failed = Signal(str)
    progress = Signal(str)

    def __init__(self, docx, xlsx, folder):
        super().__init__()
        self.args = (docx, xlsx, folder)

    def run(self):
        try:
            A = run_audit(*self.args, progress=self.progress.emit)
            self.finished.emit(A)
        except Exception:
            self.failed.emit(traceback.format_exc())


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f'{APP_NAME} — {AUTHOR}')
        self.setWindowIcon(QIcon(res('tezdenetci.ico')))
        self.resize(1500, 900)
        from .settings import make_settings, is_portable
        self.settings = make_settings()
        self.portable = is_portable()
        self.A = None
        self.items = []
        self.prev_keys = None
        self.current = None
        self.current_fixed = None
        self.current_style = 'dipnot'
        self._thread = None
        self._pending_scan = False
        self.hidden_findings = []      # kaldırılan bulgular (rapor/Excel dışa aktarımında gizlenir)
        self._skip_ops = set()         # bunların düzeltmeleri
        self.icons ={k: dot_icon(v) for k, v in LEVEL_COLORS.items()}
        self.icons['done'] = check_icon()
        self.wstate = WorkState()
        self.state_path = None
        self._state_timer = QTimer(self, singleShot=True, timeout=self.save_state)

        # ---------------- araç çubuğu
        tb = QToolBar('Ana')
        tb.setObjectName('toolbar')
        tb.setIconSize(QSize(18, 18))
        tb.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.addToolBar(tb)
        st = self.style()
        self.act_docx = QAction(st.standardIcon(QStyle.SP_FileIcon), 'Tez (.docx)', self, triggered=self.pick_docx)
        self.act_xlsx = QAction(st.standardIcon(QStyle.SP_FileDialogDetailedView), 'Bilgiler Listesi (.xlsx)', self, triggered=self.pick_xlsx)
        self.act_dir = QAction(st.standardIcon(QStyle.SP_DirIcon), 'Kaynak klasörü', self, triggered=self.pick_dir)
        self.act_scan = QAction(st.standardIcon(QStyle.SP_BrowserReload), 'Tara', self, triggered=self.scan)
        self.act_scan.setShortcut(QKeySequence('F5'))
        self.act_watch = QAction('Otomatik izle', self, checkable=True, triggered=self._watch_toggled)
        self.act_watch.setToolTip('Tez ya da Excel kaydedildiğinde kendiliğinden yeniden tarar')
        self.act_copy = QAction(st.standardIcon(QStyle.SP_DialogApplyButton), 'Doğrusunu kopyala', self, triggered=self.copy_fixed)
        self.act_copy.setShortcut(QKeySequence('Ctrl+Shift+C'))
        self.act_word = QAction(st.standardIcon(QStyle.SP_ArrowForward), 'Word’de göster', self, triggered=lambda: self.goto_word('ref'))
        self.act_word.setShortcut(QKeySequence('Ctrl+Shift+W'))
        self.act_word.setToolTip('Açık Word belgesinde bu dipnotun metindeki numarasına ya da bu paragrafa git (Ctrl+Shift+W)')
        self.act_word_text = QAction('Dipnot metnine git', self, triggered=lambda: self.goto_word('text'))
        self.act_word_text.setToolTip('Word’de bu dipnotun sayfa altındaki metnine git')
        self.act_word.setEnabled(False)
        self.act_word_text.setEnabled(False)
        self.act_excel = QAction(st.standardIcon(QStyle.SP_FileDialogContentsView), 'Excel’de göster', self, triggered=self.goto_excel)
        self.act_excel.setShortcut(QKeySequence('Ctrl+Shift+E'))
        self.act_excel.setToolTip('Bilgiler listesinde bu kaydın satırına / hücresine git (Ctrl+Shift+E)')
        self.act_excel.setEnabled(False)
        self.act_bib = QAction(st.standardIcon(QStyle.SP_FileDialogListView), 'Kaynakçada göster', self, triggered=self.goto_bib)
        self.act_bib.setShortcut(QKeySequence('Ctrl+Shift+K'))
        self.act_bib.setToolTip('Word’de tezin KAYNAKÇA bölümündeki ilgili girdiye doğrudan git (Ctrl+Shift+K).\n'
                                'Dipnotta: atıf yapılan kaynağın kaynakça girdisi. Eksik girdide: eklenmesi gereken yer.')
        self.act_bib.setEnabled(False)
        self.act_link = QAction('Köprüyü denetle', self, triggered=self.check_links)
        self.act_link.setShortcut(QKeySequence('Ctrl+Shift+L'))
        self.act_link.setToolTip('Bu kaydın Bilgiler Listesi’ndeki KAYNAK GÖSTER köprüsünü şimdi dener (Ctrl+Shift+L).\n'
                                 'Excel’de açıksa kaydetmediğiniz düzeltme de görülür; yeniden taramaya gerek yoktur.')
        self.act_link.setEnabled(False)
        self.act_dismiss = QAction('Bulguyu kaldır', self, triggered=self.dismiss_current)
        self.act_dismiss.setShortcut(QKeySequence('Ctrl+Del'))
        self.act_dismiss.setToolTip('Bu bulgunun hata olmadığını bildirir: listeden ve rapordan kalkar, düzeltmesi uygulanmaz.\n'
                                    'Ayrıntı panelindeki “geri al” bağlantısıyla geri getirilir (Ctrl+Del).')
        self.act_dismiss.setEnabled(False)
        self.act_rel_prev = QAction('◀ Önceki ilgili dipnot', self, shortcut=QKeySequence('Alt+Left'),
                                    triggered=lambda: self.goto_related(-1))
        self.act_rel_next = QAction('Sonraki ilgili dipnot ▶', self, shortcut=QKeySequence('Alt+Right'),
                                    triggered=lambda: self.goto_related(1))
        for a in (self.act_rel_prev, self.act_rel_next):
            a.setEnabled(False)
        self.act_audit_layout = QAction('Bulgular', self, checkable=True, triggered=lambda: self.set_layout('denetim'))
        self.act_audit_layout.setShortcut(QKeySequence('F8'))
        self.act_audit_layout.setToolTip('Bulgular görünümü (F8): yalnızca hata, uyarı ya da öneri içeren kayıtlar; düzeltme çalışması için.')
        self.act_def_layout = QAction('Dipnot Atlası', self, checkable=True, triggered=lambda: self.set_layout('savunma'))
        self.act_def_layout.setShortcut(QKeySequence('F9'))
        self.act_def_layout.setToolTip('Dipnot Atlası görünümü (F9): hatalı ya da hatasız BÜTÜN dipnotların listesi.\n'
                                       'Bir dipnotun kaynağını numarasıyla anında açmak için — örneğin tez savunmasında\n'
                                       'jüri bir dipnotu sorduğunda. Ctrl+G ile numaraya gidilir.')
        lg = QActionGroup(self)
        lg.addAction(self.act_audit_layout)
        lg.addAction(self.act_def_layout)
        exp_menu = QMenu(self)
        exp_menu.addAction('HTML rapor…', self.export_html)
        exp_menu.addAction('Excel: dipnot listesi + Kaynak Kütüğü…', self.export_xlsx)
        exp_menu.addAction('Word: yeni kaynakça…', self.export_bib)
        self.act_export = QAction(st.standardIcon(QStyle.SP_DialogSaveButton), 'Dışa aktar', self)
        self.act_export.setMenu(exp_menu)
        self.act_export.triggered.connect(lambda: exp_menu.exec(self.cursor().pos()))
        for a in (self.act_docx, self.act_xlsx, self.act_dir):
            tb.addAction(a)
        tb.addSeparator()
        tb.addAction(self.act_scan)
        tb.addAction(self.act_watch)
        tb.addSeparator()
        tb.addAction(self.act_copy)
        tb.addAction(self.act_word)
        tb.addAction(self.act_bib)
        tb.addAction(self.act_excel)
        tb.addAction(self.act_export)
        tb.addSeparator()
        tb.addAction(self.act_audit_layout)
        tb.addAction(self.act_def_layout)
        spacer = QWidget()
        spacer.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        tb.addWidget(spacer)
        self.paths_lbl = QLabel('')
        self.paths_lbl.setStyleSheet('padding-right:8px')
        tb.addWidget(self.paths_lbl)

        # ---------------- sol: bulgular
        left = QWidget()
        ll = QVBoxLayout(left)
        ll.setContentsMargins(4, 4, 4, 4)
        self.search = QLineEdit()
        self.search.setPlaceholderText('Ara: yazar, başlık, kelime, dipnot no…  (Ctrl+F)')
        self.search.setClearButtonEnabled(True)
        self.search.textChanged.connect(lambda: self._filter_timer.start(200))
        ll.addWidget(self.search)
        row = QHBoxLayout()
        self.lv = {}
        for k, lbl in (('hata', 'Hata'), ('uyari', 'Uyarı'), ('oneri', 'Öneri'), ('bilgi', 'Bilgi')):
            cb = QCheckBox(lbl)
            cb.setChecked(k != 'bilgi')
            cb.setIcon(self.icons[k])
            cb.stateChanged.connect(self.refresh_tree)
            self.lv[k] = cb
            row.addWidget(cb)
        ll.addLayout(row)
        row2 = QHBoxLayout()
        self.cat = QComboBox()
        self.cat.addItem('Tüm kategoriler')
        self.cat.currentIndexChanged.connect(self.refresh_tree)
        row2.addWidget(self.cat, 1)
        self.clean = QCheckBox('Temiz dipnotlar')
        self.clean.setToolTip('Bulgu olmayan dipnotları da listele')
        self.clean.stateChanged.connect(self.refresh_tree)
        row2.addWidget(self.clean)
        self.show_done = QCheckBox('İncelenenler')
        self.show_done.setToolTip('İncelendi olarak işaretlediğiniz kayıtları da listele')
        self.show_done.stateChanged.connect(self.refresh_tree)
        row2.addWidget(self.show_done)
        self.show_dismissed = QCheckBox('Kaldırılanlar')
        self.show_dismissed.setToolTip('“Bulguyu kaldır” ile kaldırdığınız bulguları da listele (geri almak için)')
        self.show_dismissed.stateChanged.connect(self.refresh_tree)
        row2.addWidget(self.show_dismissed)
        ll.addLayout(row2)
        self.tree = QTreeWidget()
        self.tree.setHeaderHidden(True)
        self.tree.setUniformRowHeights(True)
        self.tree.currentItemChanged.connect(self._selected)
        ll.addWidget(self.tree, 1)
        self._filter_timer = QTimer(self, singleShot=True, timeout=self.refresh_tree)
        dl = QDockWidget('Bulgular', self)
        dl.setObjectName('dock_findings')
        dl.setWidget(left)
        self.addDockWidget(Qt.LeftDockWidgetArea, dl)

        # ---------------- orta: ayrıntı
        center = QWidget()
        cl = QVBoxLayout(center)
        cl.setContentsMargins(4, 4, 4, 4)
        self.detail = QTextBrowser()
        self.detail.setOpenExternalLinks(False)
        self.detail.setOpenLinks(False)          # kaldır / geri al / dipnot bağlantıları uygulama içinde işlenir
        self.detail.anchorClicked.connect(self._anchor)
        cl.addWidget(self.detail, 1)
        brow = QHBoxLayout()
        self.copy_btn = QPushButton('Doğrusunu kopyala  (Ctrl+Shift+C)')
        self.copy_btn.clicked.connect(self.copy_fixed)
        self.copy_btn.setEnabled(False)
        brow.addWidget(self.copy_btn)
        self.word_btn = QPushButton('Word’de göster  (Ctrl+Shift+W)')
        self.word_btn.clicked.connect(lambda: self.goto_word('ref'))
        self.word_btn.setEnabled(False)
        brow.addWidget(self.word_btn)
        self.word_text_btn = QPushButton('Dipnot metnine git')
        self.word_text_btn.clicked.connect(lambda: self.goto_word('text'))
        self.word_text_btn.setEnabled(False)
        brow.addWidget(self.word_text_btn)
        self.bib_btn = QPushButton('Kaynakçada göster  (Ctrl+Shift+K)')
        self.bib_btn.setToolTip(self.act_bib.toolTip())
        self.bib_btn.clicked.connect(self.goto_bib)
        self.bib_btn.setEnabled(False)
        brow.addWidget(self.bib_btn)
        self.excel_btn = QPushButton('Excel’de göster  (Ctrl+Shift+E)')
        self.excel_btn.setToolTip(self.act_excel.toolTip())
        self.excel_btn.clicked.connect(self.goto_excel)
        self.excel_btn.setEnabled(False)
        brow.addWidget(self.excel_btn)
        self.link_btn = QPushButton('Köprüyü denetle  (Ctrl+Shift+L)')
        self.link_btn.setToolTip(self.act_link.toolTip())
        self.link_btn.clicked.connect(self.check_links)
        self.link_btn.setEnabled(False)
        brow.addWidget(self.link_btn)
        brow.addStretch(1)
        cl.addLayout(brow)
        brow2 = QHBoxLayout()
        self.review_btn = QPushButton('✓ İncelendi  (Ctrl+D)')
        self.review_btn.setCheckable(True)
        self.review_btn.setToolTip('Bu kaydı incelendi olarak işaretle ve sıradakine geç. Tekrar basınca işaret kalkar.')
        self.review_btn.clicked.connect(self.toggle_reviewed)
        self.review_btn.setEnabled(False)
        brow2.addWidget(self.review_btn)
        self.dismiss_btn = QPushButton('✗ Bulguyu kaldır  (Ctrl+Del)')
        self.dismiss_btn.setToolTip(self.act_dismiss.toolTip())
        self.dismiss_btn.clicked.connect(self.dismiss_current)
        self.dismiss_btn.setEnabled(False)
        brow2.addWidget(self.dismiss_btn)
        self.rel_prev_btn = QPushButton('◀')
        self.rel_prev_btn.setToolTip('Bu bulgunun ilgilendirdiği önceki dipnot (Alt+←)')
        self.rel_prev_btn.clicked.connect(lambda: self.goto_related(-1))
        self.rel_lbl = QLabel('')
        self.rel_next_btn = QPushButton('▶')
        self.rel_next_btn.setToolTip('Bu bulgunun ilgilendirdiği sonraki dipnot (Alt+→)')
        self.rel_next_btn.clicked.connect(lambda: self.goto_related(1))
        self.follow = QComboBox()
        self.follow.addItems(FOLLOW_MODES)
        try:
            self.follow.setCurrentIndex(min(3, max(0, int(self.settings.value('follow', 1)))))
        except (TypeError, ValueError):
            self.follow.setCurrentIndex(1)
        self.follow.setToolTip('◀ ▶ ile ilgili dipnotlar arasında gezinirken o dipnotu Word’de ve/veya\n'
                               'Bilgiler Listesi’nde (Excel) de göster. Excel satırları arasında gezinirken her zaman Excel’de gösterilir.')
        self.follow.currentIndexChanged.connect(lambda i: self.settings.setValue('follow', i))
        for w_ in (self.rel_prev_btn, self.rel_lbl, self.rel_next_btn, self.follow):
            w_.setVisible(False)
            brow2.addWidget(w_)
        self.copy_lbl = QLabel('')
        brow2.addWidget(self.copy_lbl, 1)
        cl.addLayout(brow2)
        self.setCentralWidget(center)

        # ---------------- sağ: kaynak
        self.viewer = SourceViewer()
        try:
            self.viewer.offsets = json.loads(self.settings.value('offsets', '{}'))
        except Exception:
            self.viewer.offsets = {}
        self.viewer.offsetChanged.connect(self._save_offset)
        dr = QDockWidget('Kaynak', self)
        dr.setObjectName('dock_source')
        dr.setWidget(self.viewer)
        self.addDockWidget(Qt.RightDockWidgetArea, dr)

        # ---------------- Dipnot Atlası (savunma çalışma alanı)
        atlas = QWidget()
        al = QVBoxLayout(atlas)
        al.setContentsMargins(4, 4, 4, 4)
        arow = QHBoxLayout()
        self.atlas_search = QLineEdit()
        self.atlas_search.setPlaceholderText('Dipnot no, yazar, eser, kelime…   (Ctrl+G: numaraya git)')
        self.atlas_search.setClearButtonEnabled(True)
        self.atlas_search.textChanged.connect(lambda: self._atlas_timer.start(200))
        arow.addWidget(self.atlas_search, 1)
        self.atlas_count = QLabel('')
        arow.addWidget(self.atlas_count)
        al.addLayout(arow)
        self.atlas = QTreeWidget()
        self.atlas.setColumnCount(5)
        self.atlas.setHeaderLabels(['No', 'Dipnot', 'Kaynak', 's.', 'Bölüm'])
        self.atlas.setRootIsDecorated(False)
        self.atlas.setUniformRowHeights(True)
        self.atlas.setAlternatingRowColors(True)
        self.atlas.setSelectionBehavior(QAbstractItemView.SelectRows)
        hh = self.atlas.header()
        hh.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(1, QHeaderView.Stretch)
        hh.setSectionResizeMode(2, QHeaderView.Interactive)
        hh.setSectionResizeMode(3, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(4, QHeaderView.Interactive)
        hh.setStretchLastSection(False)
        self.atlas.currentItemChanged.connect(self._atlas_selected)
        al.addWidget(self.atlas, 1)
        self._atlas_timer = QTimer(self, singleShot=True, timeout=self.refresh_atlas)
        self.dock_atlas = QDockWidget('Dipnot Atlası', self)
        self.dock_atlas.setObjectName('dock_atlas')
        self.dock_atlas.setWidget(atlas)
        self.addDockWidget(Qt.LeftDockWidgetArea, self.dock_atlas)
        self.tabifyDockWidget(dl, self.dock_atlas)
        dl.raise_()
        self.dock_findings = dl
        self.dock_source = dr
        self.resizeDocks([dl, dr], [420, 560], Qt.Horizontal)

        # ---------------- menüler
        m = self.menuBar().addMenu('&Dosya')
        for a in (self.act_docx, self.act_xlsx, self.act_dir):
            m.addAction(a)
        m.addSeparator()
        m.addMenu(exp_menu).setText('Dışa aktar')
        m.addSeparator()
        m.addAction('Çalışma durumunu dışa aktar…', self.export_state)
        m.addAction('Çalışma durumunu içe aktar…', self.import_state)
        m.addAction('Çalışma durumu dosyasının yerini göster', self.show_state_path)
        m.addSeparator()
        m.addAction('Çıkış', self.close)
        v = self.menuBar().addMenu('&Görünüm')
        v.addAction(self.act_audit_layout)
        v.addAction(self.act_def_layout)
        v.addSeparator()
        v.addAction(dl.toggleViewAction())
        v.addAction(self.dock_atlas.toggleViewAction())
        v.addAction(dr.toggleViewAction())
        v.addSeparator()
        tm = v.addMenu('Tema')
        self.theme_group = QActionGroup(self)
        for name in list(THEMES) + [CUSTOM]:
            a = QAction(name, self, checkable=True)
            a.triggered.connect(lambda _=False, n=name: self.apply_theme(n))
            self.theme_group.addAction(a)
            tm.addAction(a)
        tm.addSeparator()
        tm.addAction('Özel Temayı Düzenle…', self.edit_custom_theme)
        nxt = QAction('Sıradaki tema', self, shortcut=QKeySequence('Ctrl+T'), triggered=self.next_theme)
        tm.addAction(nxt)
        self.addAction(nxt)
        g = self.menuBar().addMenu('&Git')
        act_goto = QAction('Dipnot numarasına git…', self, shortcut=QKeySequence('Ctrl+G'), triggered=self.goto_number)
        g.addAction(act_goto)
        self.addAction(act_goto)
        self.act_review = QAction('İncelendi olarak işaretle / geri al', self, shortcut=QKeySequence('Ctrl+D'),
                                  triggered=lambda: self.toggle_reviewed(None))
        g.addAction(self.act_review)
        self.addAction(self.act_review)
        g.addAction(self.act_dismiss)
        self.addAction(self.act_dismiss)
        g.addSeparator()
        g.addAction(self.act_rel_prev)
        g.addAction(self.act_rel_next)
        self.addAction(self.act_rel_prev)
        self.addAction(self.act_rel_next)
        g.addSeparator()
        g.addAction(self.act_word)
        g.addAction(self.act_word_text)
        g.addAction(self.act_bib)
        g.addAction(self.act_excel)
        g.addAction(self.act_link)
        self.addAction(self.act_link)
        h = self.menuBar().addMenu('&Yardım')
        act_manual = QAction('Kullanım Kılavuzu', self, shortcut=QKeySequence('F1'), triggered=self.show_manual)
        h.addAction(act_manual)
        self.addAction(act_manual)
        h.addAction('Kısayollar', self.show_help)
        h.addSeparator()
        h.addAction('Lisans ve Bildirimler', lambda: LicenseDialog(self).exec())
        h.addAction(f'{APP_NAME} Hakkında', lambda: AboutDialog(self).exec())
        self.addAction(QAction(self, shortcut=QKeySequence('Ctrl+F'), triggered=lambda: (self.search.setFocus(), self.search.selectAll())))

        self.status = self.statusBar()
        credit = QLabel(f'{APP_NAME} {__version__} · © {AUTHOR}')
        self.credit_lbl = credit
        credit.setToolTip(f'{APP_NAME}, {AUTHOR} tarafından akademik çalışmalara yardımcı olmak amacıyla tasarlanmıştır.')
        self.progress_lbl = QLabel('')
        self.status.addPermanentWidget(self.progress_lbl)
        self.status.addPermanentWidget(credit)
        # ---------------- izleme
        self.watcher = QFileSystemWatcher(self)
        self.watcher.fileChanged.connect(self._file_changed)
        self._rescan_timer = QTimer(self, singleShot=True, timeout=self._auto_rescan)

        # ---------------- ayarları geri yükle
        self.docx = self.settings.value('docx', '')
        self.xlsx = self.settings.value('xlsx', '')
        self.folder = self.settings.value('folder', '')
        g = self.settings.value('geometry')
        if g:
            self.restoreGeometry(g)
        s = self.settings.value('state')
        if s:
            self.restoreState(s)
        self.act_watch.setChecked(self.settings.value('watch', 'true') == 'true')
        self.load_state()
        try:
            self.custom_theme = (self.wstate.custom_theme or json.loads(self.settings.value('custom_theme', '') or 'null')
                                 or dict(THEMES[DEFAULT_THEME]))
        except Exception:
            self.custom_theme = dict(THEMES[DEFAULT_THEME])
        self.apply_theme(self.wstate.theme or self.settings.value('theme', DEFAULT_THEME), save=False)
        self.act_audit_layout.setChecked(True)
        self._update_paths()
        self.detail.setHtml(welcome_html())
        if self.docx and self.xlsx and os.path.exists(self.docx) and os.path.exists(self.xlsx):
            QTimer.singleShot(200, self.scan)

    # ------------------------------------------------------------------ dosya seçimi
    def pick_docx(self):
        p, _ = QFileDialog.getOpenFileName(self, 'Tez dosyası', os.path.dirname(self.docx or ''), 'Word (*.docx)')
        if p:
            self.docx = p
            self.settings.setValue('docx', p)
            self.prev_keys = None      # başka tezle karşılaştırma yapılmasın
            self.wstate = WorkState()
            self.load_state()
            self._update_paths()
            self.scan()

    def pick_xlsx(self):
        p, _ = QFileDialog.getOpenFileName(self, 'Bilgiler listesi', os.path.dirname(self.xlsx or ''), 'Excel (*.xlsx *.xlsm)')
        if p:
            self.xlsx = p
            self.settings.setValue('xlsx', p)
            self.prev_keys = None
            guess = os.path.join(os.path.dirname(p), 'Tüm Kaynaklar')
            if not self.folder and os.path.isdir(guess):
                self.folder = guess
                self.settings.setValue('folder', guess)
            self._update_paths()
            self.scan()

    def pick_dir(self):
        p = QFileDialog.getExistingDirectory(self, 'Kaynak klasörü (Tüm Kaynaklar)', self.folder or os.path.dirname(self.xlsx or ''))
        if p:
            self.folder = p
            self.settings.setValue('folder', p)
            self._update_paths()
            self.scan()

    def _update_paths(self):
        def b(p):
            return os.path.basename(p) if p else '—'
        self.paths_lbl.setText(f'Tez: {b(self.docx)}   ·   Liste: {b(self.xlsx)}   ·   Klasör: {b(self.folder)}')

    # ------------------------------------------------------------------ tarama
    def scan(self):
        if not (self.docx and self.xlsx):
            self.status.showMessage('Önce tez (.docx) ve bilgiler listesi (.xlsx) seçin.', 6000)
            return
        if self._thread is not None:
            # süren tarama bitince seçili dosyalarla yeniden taranır
            self._pending_scan = True
            return
        self._pending_scan = False
        self.act_scan.setEnabled(False)
        self.status.showMessage('Taranıyor…')
        self._thread = QThread(self)
        self._worker = AuditWorker(self.docx, self.xlsx, self.folder or None)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        # lambda değil QObject yöntemi: ileti ana iş parçacığına kuyruklanır (lambda tarama iş parçacığında çalışır)
        self._worker.progress.connect(self.status.showMessage)
        self._worker.finished.connect(self._scan_done)
        self._worker.failed.connect(self._scan_failed)
        self._thread.start()

    def _end_thread(self):
        self._thread.quit()
        self._thread.wait()
        self._thread = None
        self.act_scan.setEnabled(True)

    def _rescan_if_pending(self):
        if getattr(self, '_pending_scan', False):
            QTimer.singleShot(0, self.scan)
            return True
        return False

    def _scan_failed(self, tb):
        self._end_thread()
        if self._rescan_if_pending():
            return
        self.status.showMessage('Tarama başarısız', 8000)
        QMessageBox.warning(self, 'Tarama başarısız',
                            'Dosya okunamadı. Tez Word’de açıksa ve yeni kaydedildiyse birkaç saniye sonra tekrar deneyin.\n\n' + tb[-1500:])

    def _scan_done(self, A):
        self._end_thread()
        pending = self._rescan_if_pending()
        if pending and (A.paths['docx'], A.paths['xlsx']) != (self.docx, self.xlsx):
            return      # tarama sürerken başka dosya seçildi; eski dosyanın sonucu gösterilmez
        keys = finding_keys(A)
        diff_msg = ''
        if self.prev_keys is not None:
            new = len(keys - self.prev_keys)
            gone = len(self.prev_keys - keys)
            diff_msg = f' · önceki taramaya göre {new} yeni, {gone} giderilmiş bulgu'
        self.prev_keys = keys
        self.A = A
        self.items = build_items(A)
        if self.state_path:
            self.wstate.load(self.state_path)      # başka bilgisayarda yapılan işaretler
            self.viewer.offsets.update(self.wstate.offsets)
        legacy = []
        for it in self.items:
            it.key = item_key(A, it)
            legacy += [(legacy_finding_key(it.key, f), finding_key(it.key, f)) for f in it.all_findings]
        if self.wstate.migrate(legacy):
            self._state_timer.start(1500)
        self._apply_dismissals()
        cats = sorted({f.cat for it in self.items for f in it.all_findings})
        cur = self.cat.currentText()
        self.cat.blockSignals(True)
        self.cat.clear()
        self.cat.addItem('Tüm kategoriler')
        self.cat.addItems(cats)
        i = self.cat.findText(cur)
        self.cat.setCurrentIndex(max(0, i))
        self.cat.blockSignals(False)
        prev_key = getattr(self.current, 'key', None) if self.current else self.wstate.last
        self.current = None
        self.refresh_tree()
        self.refresh_atlas()
        self._watch()
        self._restore(prev_key)
        self._update_progress()
        n_h = sum(1 for it in self.items for f in it.findings if f.level == 'hata')
        import time as _t
        try:
            saved = _t.strftime('%H:%M:%S', _t.localtime(os.path.getmtime(self.docx)))
        except OSError:
            saved = '?'
        self.status.showMessage(f'{_t.strftime("%H:%M:%S")} tarandı (tezin son kaydı {saved}) · {len(A.doc.footnotes)} dipnot · '
                                f'{len(A.sources)} kaynak · {n_h} hata · {A.elapsed:.1f} sn{diff_msg}')

    # ------------------------------------------------------------------ ağaç
    def refresh_tree(self):
        if not self.items:
            return
        term = search_fold(self.search.text().strip())
        levels = {k for k, cb in self.lv.items() if cb.isChecked()}
        cat = self.cat.currentText() if self.cat.currentIndex() > 0 else None
        keep_key = getattr(self.current, 'key', None) if self.current else None
        show_done = self.show_done.isChecked()
        show_dismissed = self.show_dismissed.isChecked()
        self.tree.blockSignals(True)
        self.tree.clear()
        groups = {}
        reselect = None
        for it in self.items:
            fs = [f for f in it.findings if f.level in levels and (cat is None or f.cat == cat)]
            gone = [f for f in it.dismissed if f.level in levels and (cat is None or f.cat == cat)] if show_dismissed else []
            only_gone = not fs and bool(gone)
            if not fs and not gone and not (it.kind == 'dipnot' and self.clean.isChecked() and not it.findings and cat is None):
                continue
            if term and term not in it.search and term not in search_fold(it.title):
                continue
            done = self.is_reviewed(it)
            if done and not show_done and getattr(it, 'key', None) != keep_key:
                continue
            g = groups.get(it.group)
            if g is None:
                g = QTreeWidgetItem([it.group])
                f = g.font(0)
                f.setBold(True)
                g.setFont(0, f)
                groups[it.group] = g
            lvl = min(fs, key=lambda f: ['hata', 'uyari', 'oneri', 'bilgi'].index(f.level)).level if fs else 'ok'
            label = it.label or it.title
            if it.kind == 'dipnot' and (fs or gone):
                label += '  —  ' + ', '.join(sorted({f.cat for f in fs or gone}))
            ch = QTreeWidgetItem([('✗ ' if only_gone else '✓ ' if done else '') + label])
            ch.setIcon(0, self.icons['done'] if done else self.icons['bilgi'] if only_gone else self.icons[lvl])
            if done or only_gone:
                ch.setForeground(0, self.palette().color(self.palette().ColorGroup.Disabled, self.palette().ColorRole.Text))
            ch.setData(0, Qt.UserRole, it)
            ch.setToolTip(0, '\n'.join(f'{f.cat}: {f.msg}\n    Yer: {place(self.A, f)}' for f in fs[:8]) +
                          ''.join(f'\n(kaldırıldı) {f.cat}: {f.msg}' for f in gone[:4]))
            g.addChild(ch)
            if keep_key and getattr(it, 'key', None) == keep_key:
                reselect = ch
        for name in GROUP_ORDER:
            if name in groups:
                g = groups[name]
                g.setText(0, f'{name}  ({g.childCount()})')
                self.tree.addTopLevelItem(g)
                g.setExpanded(name in (G_FN, G_BODY, G_WBIB, G_FILES))
        self.tree.blockSignals(False)
        if reselect:
            self.tree.setCurrentItem(reselect)

    def _selected(self, cur, prev):
        if cur is None:
            return
        it = cur.data(0, Qt.UserRole)
        if it is None:
            return
        self._show_item(it)

    def _show_item(self, it):
        same = it is getattr(self, '_last_shown', None)
        sb = self.detail.verticalScrollBar().value() if same else 0
        self.current = it
        html_, fixed, style = detail(self.A, it, self._skip_ops)
        self.current_fixed = fixed
        self.current_style = style
        self.detail.setHtml(html_)
        self.detail.verticalScrollBar().setValue(sb)
        self._last_shown = it
        if getattr(it, 'key', None):
            self.wstate.last = it.key
            self.wstate.touch()
            self._state_timer.start(1500)
        self.review_btn.setEnabled(True)
        self.review_btn.setChecked(self.is_reviewed(it))
        self.copy_btn.setEnabled(fixed is not None)
        self.act_copy.setEnabled(fixed is not None)
        if not same:
            self._row_pos = -1      # Excel hücreleri arasında gezinti baştan
        word_ok = it.kind in ('dipnot', 'govde', 'wbib', 'eski')
        self.word_btn.setEnabled(word_ok)
        self.act_word.setEnabled(word_ok)
        self.word_text_btn.setEnabled(it.kind == 'dipnot')
        self.act_word_text.setEnabled(it.kind == 'dipnot')
        link_ok = bool(self._link_rows(it))
        self.link_btn.setEnabled(link_ok)
        self.act_link.setEnabled(link_ok)
        bib_ok = bool(self._bib_targets(it))
        self.bib_btn.setEnabled(bib_ok)
        self.act_bib.setEnabled(bib_ok)
        excel_ok = self._excel_target(it) is not None
        self.excel_btn.setEnabled(excel_ok)
        self.act_excel.setEnabled(excel_ok)
        self.dismiss_btn.setEnabled(bool(it.findings))
        self.act_dismiss.setEnabled(bool(it.findings))
        self._update_related(it)
        self.copy_lbl.setText('')
        if it.sources and not same:
            self.viewer.show_sources(it.sources, self.A.source_paths)

    # ------------------------------------------------------------------ bulguyu kaldır
    def _apply_dismissals(self):
        """Kaldırılan bulguları kayıtların etkin listesinden ayırır; düzeltmelerinin atlanacağı kümeyi kurar."""
        dis = self.wstate.dismissed
        for it in self.items:
            it.findings = [f for f in it.all_findings if finding_key(it.key, f) not in dis]
            it.dismissed = [f for f in it.all_findings if finding_key(it.key, f) in dis]
            it.fkeys = [finding_key(it.key, f) for f in it.findings] or [it.key]
        self.hidden_findings = self._hidden()
        self._skip_ops = skipped_ops(self.A.findings, self.hidden_findings) if self.A else set()

    def _hidden(self):
        """Raporda gizlenecek bulgular: bulgunun göründüğü her kayıtta kaldırılmış olanlar."""
        seen, kept = {}, set()
        for it in self.items:
            for f in it.dismissed:
                seen[id(f)] = f
            kept.update(id(f) for f in it.findings)
        return [f for k, f in seen.items() if k not in kept]

    def _set_dismissed(self, findings, on):
        """Bulguları kaldırır / geri getirir. Aynı bulgu birden çok dipnotta görünüyorsa (ör. birleştirme) hepsinde."""
        ids = {id(f) for f in findings}
        keys = [finding_key(it.key, f) for it in self.items for f in it.all_findings if id(f) in ids]
        if not keys:
            return
        self.wstate.dismiss(keys, on)
        self.save_state()
        it = self.current
        self._apply_dismissals()
        nxt = self._next_tree_item() if on and it is not None and not it.findings else None
        self.refresh_tree()
        self.refresh_atlas()
        self._update_progress()
        if nxt is not None and self._select_key(nxt):
            pass
        elif it is not None:
            self._show_item(it)
        n = len(findings)
        self.status.showMessage(
            (f'{n} bulgu kaldırıldı (hata değil). Geri almak için ayrıntı panelindeki “geri al” bağlantısını kullanın; '
             'liste için “Kaldırılanlar” kutusunu işaretleyin.') if on else f'{n} bulgu geri getirildi.', 8000)

    def dismiss_current(self):
        it = self.current
        if it is None or not it.findings:
            return
        uniq = []
        for f in sorted(it.findings, key=lambda f: LEVELS[f.level]):
            if not any((g.cat, g.msg) == (f.cat, f.msg) for g in uniq):
                uniq.append(f)
        if len(uniq) == 1:
            self._set_dismissed(it.findings, True)
            return
        # birden çok bulgu: hangisinin kaldırılacağı sorulur
        m = QMenu(self)
        for f in uniq:
            txt = f'{f.cat}: {f.msg}'
            a = m.addAction(txt if len(txt) <= 90 else txt[:90] + '…')
            a.setData(f)
        m.addSeparator()
        a_all = m.addAction(f'Bu kayıttaki bütün bulgular ({len(it.findings)})')
        chosen = m.exec(self.dismiss_btn.mapToGlobal(self.dismiss_btn.rect().topLeft()))
        if chosen is None:
            return
        if chosen is a_all:
            self._set_dismissed(it.findings, True)
        else:
            f0 = chosen.data()
            self._set_dismissed([f for f in it.findings if (f.cat, f.msg) == (f0.cat, f0.msg)], True)

    def _anchor(self, url):
        """Ayrıntı panelindeki bağlantılar: dismiss:i, undo:i (bulgu sırası), fn:N (dipnota git)."""
        s = url.toString()
        kind, _, val = s.partition(':')
        it = self.current
        if kind in ('dismiss', 'undo') and it is not None and val.isdigit() and int(val) < len(it.all_findings):
            f0 = it.all_findings[int(val)]
            same = [f for f in it.all_findings if (f.cat, f.msg) == (f0.cat, f0.msg)]
            self._set_dismissed(same, kind == 'dismiss')
        elif kind == 'fn' and val.isdigit():
            self.goto_footnote_item(int(val))
            self._follow_external()
        elif kind == 'row':
            r, _, c = val.partition(':')
            if r.isdigit() and it is not None:
                cells = it.related_rows()
                if (int(r), c) in cells:
                    self._row_pos = cells.index((int(r), c))
                    self._update_related(it)
                self._excel_cell(int(r), c)

    # ------------------------------------------------------------------ ilgili dipnotlar / Excel hücreleri arasında gezinti
    def _update_related(self, it):
        """◀ ▶ düğmeleri: dipnot kaydında bulgunun ilgilendirdiği dipnotlar, Excel kaydında ilgili hücreler."""
        cells = it.related_rows() if it.kind == 'excel' else []
        nums = [] if cells else it.related_footnotes()
        show = len(cells) > 1 or len(nums) > 1
        for w_ in (self.rel_prev_btn, self.rel_lbl, self.rel_next_btn):
            w_.setVisible(show)
        self.follow.setVisible(len(nums) > 1)
        self.act_rel_prev.setEnabled(show)
        self.act_rel_next.setEnabled(show)
        if len(cells) > 1:
            pos = getattr(self, '_row_pos', -1)
            cur = f' ({cells[pos][1]}{cells[pos][0]})' if 0 <= pos < len(cells) else ''
            self.rel_lbl.setText(f'Excel hücresi {pos + 1} / {len(cells)}{cur}' if pos >= 0 else f'{len(cells)} Excel hücresi')
            self.rel_lbl.setToolTip('◀ ▶ her basışta Bilgiler Listesi’nde sıradaki hücreyi seçer (Alt+← / Alt+→)')
            self.rel_prev_btn.setToolTip('Önceki Excel hücresi (Alt+←)')
            self.rel_next_btn.setToolTip('Sonraki Excel hücresi (Alt+→)')
        elif len(nums) > 1:
            pos = nums.index(it.ref) + 1 if it.kind == 'dipnot' and it.ref in nums else 0
            self.rel_lbl.setText(f'İlgili dipnot {pos} / {len(nums)}' if pos else f'{len(nums)} ilgili dipnot')
            self.rel_lbl.setToolTip('Bu kaydın bulgularının ilgilendirdiği dipnotlar: ' + ', '.join(map(str, nums)))
            self.rel_prev_btn.setToolTip('Bu bulgunun ilgilendirdiği önceki dipnot (Alt+←)')
            self.rel_next_btn.setToolTip('Bu bulgunun ilgilendirdiği sonraki dipnot (Alt+→)')

    def goto_related(self, step):
        it = self.current
        if it is None:
            return
        cells = it.related_rows() if it.kind == 'excel' else []
        if len(cells) > 1:
            pos = getattr(self, '_row_pos', -1)
            pos = (pos + step) % len(cells) if pos >= 0 else (0 if step > 0 else len(cells) - 1)
            self._row_pos = pos
            self._update_related(it)
            self._excel_cell(*cells[pos])
            return
        nums = it.related_footnotes()
        if len(nums) < 2:
            return
        if it.kind == 'dipnot' and it.ref in nums:
            target = nums[(nums.index(it.ref) + step) % len(nums)]
        else:
            target = nums[0] if step > 0 else nums[-1]
        self.goto_footnote_item(target)
        self._follow_external()

    def _follow_external(self):
        """Gezintide seçilen dipnotu, seçime göre Word'de ve/veya Excel'de de gösterir."""
        mode = self.follow.currentIndex()
        if mode in (1, 3):
            self.goto_word('ref')
        if mode in (2, 3):
            self.goto_excel()

    def goto_footnote_item(self, num):
        it = next((x for x in self.items if x.kind == 'dipnot' and x.ref == num), None)
        if it is None:
            return
        if not self._select_key(it.key):
            # süzgeç yüzünden listede görünmüyorsa yine de gösterilir
            self.tree.blockSignals(True)
            self.tree.setCurrentItem(None)
            self.tree.blockSignals(False)
        if self.current is not it:
            # satır zaten seçiliyse Qt seçim sinyali vermez; ayrıntı paneli elle güncellenir
            self._show_item(it)

    # ------------------------------------------------------------------ Word: kaynakça girdisi
    def _bib_targets(self, it):
        """Tezin KAYNAKÇA bölümünde gidilecek girdiler: [(girdi sırası, menü adı, durum notu)]."""
        A = self.A
        if A is None or it is None or not A.doc.bib:
            return []
        if it.kind == 'wbib':
            return [(it.ref, '', '')]
        if it.kind == 'eski':
            i = next((k for k, b in enumerate(A.doc.bib) if b is it.ref), None)
            return [(i, '', '')] if i is not None else []
        if it.kind == 'kaynakca':
            i = A.src_bib.get(it.ref.source.sid)
            return [(i, '', '')] if i is not None else []
        if it.kind == 'eksik':
            fx = it.all_findings[0].fix
            if fx is None:
                return []
            pos = A._bib_position(fx.text)
            if pos:
                return [(pos - 1, '', 'Eksik girdi seçili girdiden HEMEN SONRA eklenmeli (alfabetik yeri).')]
            return [(0, '', 'Eksik girdi kaynakçanın EN BAŞINA, seçili girdiden önce eklenmeli.')]
        if it.kind == 'dipnot':
            out, seen = [], set()
            for s, loc, form in it.sources:
                i = A.src_bib.get(s.sid)
                if i is not None and i not in seen:
                    seen.add(i)
                    out.append((i, (s.kisa.text or s.kay.text)[:70], ''))
            return out
        return []

    def goto_bib(self):
        it = self.current
        targets = self._bib_targets(it)
        if not targets:
            return
        i, _, note = targets[0]
        if len(targets) > 1:
            # dipnotta birden çok kaynak: hangisinin kaynakça girdisi?
            m = QMenu(self)
            for t in targets:
                a = m.addAction(t[1] or f'{t[0] + 1}. girdi')
                a.setData(t)
            chosen = m.exec(self.bib_btn.mapToGlobal(self.bib_btn.rect().topLeft()))
            if chosen is None:
                return
            i, _, note = chosen.data()
        ok, msg = wordlink.available()
        if not ok:
            QMessageBox.information(self, 'Word bağlantısı', msg)
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            adj, phys, _ = wordlink.goto_text(self.docx, self.A.doc.bib[i].rt.text[:80], from_end=True, paragraph=True)
            pg = f' — Word’de {adj}. sayfa' if adj else ''
            self.status.showMessage(f'Kaynakçanın {i + 1}. girdisi Word’de seçildi{pg}. {note}', 12000)
        except wordlink.WordLinkError as e:
            QMessageBox.information(self, 'Word bağlantısı', str(e))
        except Exception as e:
            QMessageBox.warning(self, 'Word bağlantısı', f'Word’e ulaşılamadı: {e}')
        finally:
            QApplication.restoreOverrideCursor()

    # ------------------------------------------------------------------ köprüyü denetle
    def _link_rows(self, it):
        """Bu kaydın KAYNAK GÖSTER köprüsü denetlenecek Bilgiler Listesi satırları (ExRow)."""
        A = self.A
        if A is None or it is None or not self.xlsx:
            return []
        by_row = {r.row: r for r in A.rows}
        if it.kind == 'dipnot':
            r = next((r for r in A.rows if r.num == it.ref), None)
            return [r] if r is not None else []
        if it.kind == 'excel':
            cells = it.related_rows()
            pos = getattr(self, '_row_pos', -1)
            if 0 <= pos < len(cells):
                cells = [cells[pos]]          # ◀ ▶ ile bir hücreye gelindiyse yalnız o
            nums = list(dict.fromkeys(r for r, c in cells if r in by_row))     # aynı satır bir kez
            if not nums and isinstance(it.ref.ref, int) and it.ref.ref in by_row:
                nums = [it.ref.ref]
            return [by_row[n] for n in nums]
        src = None
        if it.kind == 'kaynakca':
            src = it.ref.source
        elif it.kind == 'wbib':
            src = A.bib_match.get(it.ref)
        elif it.kind == 'dosya':
            src = next((s for s in A.sources if s.sid == it.ref.ref), None)
        elif it.kind == 'eksik':
            fx = it.all_findings[0].fix
            src = next((s for s in A.sources if fx is not None and s.kay.text == fx.text), None)
        return list(src.rows) if src is not None else []

    def check_links(self):
        """Seçili kaydın köprülerini güncel hâliyle (Excel'de açıksa oradan, değilse kaydedilmiş dosyadan) dener."""
        import html as _html
        from ..files_audit import check_link, FileIndex
        from ..registry import read_links
        it = self.current
        rows = self._link_rows(it)
        if not rows:
            return
        sheet = rows[0].sheet
        nums = [r.row for r in rows]
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            live = wordlink.read_links_live(self.xlsx, sheet, nums)
            src_txt = 'açık Excel’den (kaydedilmemiş değişiklikler dahil)'
            if live is None:
                live = read_links(self.xlsx, sheet, nums)
                src_txt = 'kaydedilmiş Excel dosyasından'
            idx = getattr(self.A, 'file_index', None) or FileIndex(self.folder or None)
            base = os.path.dirname(os.path.abspath(self.xlsx))
            res = []
            for r in rows:
                link, col = live.get(r.row, (None, ''))
                col = col or r.link_col or 'E'
                st, path, hint = check_link(link, r.dosya, base, idx)
                res.append((r, col, link, st, path, hint))
        except Exception as e:
            QMessageBox.warning(self, 'Köprü denetimi', f'Bilgiler Listesi okunamadı: {e}')
            return
        finally:
            QApplication.restoreOverrideCursor()
        E_ = _html.escape
        icon = {'ok': '✓', 'farkli': '⚠', 'kirik': '✗', 'yok': '–', 'web': '·', 'formul': '?', 'ic': '·'}
        lines = []
        for r, col, link, st, path, hint in res[:80]:
            head = f'<b>{col}{r.row}</b> ({r.row}. satır{", " + str(r.num) + ". dipnot" if r.num is not None else ""}): '
            if st == 'ok':
                body = f'açılıyor → {E_(os.path.basename(path))}'
            elif st == 'farkli':
                body = (f'açılıyor ama <b>başka dosyaya</b> gidiyor: {E_(os.path.basename(path))} '
                        f'(DOSYA ADI sütununda “{E_(r.dosya)}”)')
            elif st == 'kirik':
                body = f'<b>AÇILMIYOR</b>: “{E_(link)}” bulunamadı{E_(hint)}'
            elif st == 'yok':
                body = 'bu satırda köprü yok'
            elif st == 'web':
                body = f'web adresi, denetlenmedi: {E_(link)}'
            elif st == 'formul':
                body = '=HYPERLINK formülü başka hücreden hesaplanıyor, denetlenemedi'
            else:
                body = f'çalışma kitabı içi bağlantı: {E_(link)}'
            lines.append(f'{icon.get(st, "")} {head}{body}')
        from collections import Counter
        cnt = Counter(x[3] for x in res)
        summ = (f'{len(res)} satır denetlendi: {cnt.get("ok", 0)} açılıyor'
                + (f', <b>{cnt["kirik"]} açılmıyor</b>' if cnt.get('kirik') else '')
                + (f', {cnt["farkli"]} başka dosyaya gidiyor' if cnt.get('farkli') else '')
                + (f', {cnt["yok"]} satırda köprü yok' if cnt.get('yok') else '') + '.')
        more = f'<br>… ve {len(res) - 80} satır daha' if len(res) > 80 else ''
        box = QMessageBox(self)
        box.setWindowTitle('Köprü denetimi')
        box.setIcon(QMessageBox.Warning if cnt.get('kirik') or cnt.get('farkli') else QMessageBox.Information)
        box.setTextFormat(Qt.RichText)
        box.setText(f'{summ}<br><span style="color:gray">Köprüler {src_txt} okundu.</span><br><br>'
                    + '<br>'.join(lines) + more)
        first = next((x for x in res if x[4]), None)
        b_open = box.addButton('Dosyayı aç', QMessageBox.ActionRole) if first else None
        b_view = box.addButton('Kaynak panelinde göster', QMessageBox.ActionRole) if first else None
        box.addButton(QMessageBox.Close)
        box.exec()
        if first and box.clickedButton() is b_open:
            QDesktopServices.openUrl(QUrl.fromLocalFile(first[4]))
        elif first and box.clickedButton() is b_view:
            self.viewer.open_path(first[4])
        self.status.showMessage('Köprü denetimi: ' + re.sub(r'<[^>]+>', '', summ), 10000)

    # ------------------------------------------------------------------ Excel
    def _excel_target(self, it):
        """(satır, sütun harfi, sayfa) ya da None. Sütunlar: A no, B tam, C kısa, D kaynakça, E köprü, F dosya adı."""
        A = self.A
        if A is None or not self.xlsx:
            return None
        if it.kind == 'dipnot':
            r = next((r for r in A.rows if r.num == it.ref), None)
            if r is None:
                return None
            return r.row, ('B' if r.tam.text.strip() or not r.kisa.text.strip() else 'C'), r.sheet
        sheet = A.rows[0].sheet if A.rows else ''
        if it.kind in ('kaynakca', 'wbib', 'eksik'):
            # yeni kaynakça girdisi / tezdeki girdinin Excel karşılığı / kaynakçada eksik kaynak → KAYNAKÇA (D) hücresi
            if it.kind == 'kaynakca':
                src = it.ref.source
            elif it.kind == 'wbib':
                src = A.bib_match.get(it.ref)
            else:
                fx = it.all_findings[0].fix
                src = next((s for s in A.sources if fx is not None and s.kay.text == fx.text), None)
            rows = src.rows if src is not None else []
            r = next((r for r in rows if r.kay.text.strip()), rows[0] if rows else None)
            return (r.row, 'D', r.sheet) if r else None
        if it.kind == 'dosya':
            src = next((s for s in A.sources if s.sid == it.ref.ref), None)
            if src is None or not src.rows:
                return None
            r = src.rows[0]
            return r.row, ('F' if r.dosya else 'E'), r.sheet
        if it.kind == 'excel':
            f = it.ref
            cells = it.related_rows()
            if cells:
                # bulgunun kendi hücre listesi; ◀ ▶ ile gezinildiyse o anki hücre
                pos = getattr(self, '_row_pos', -1)
                r, col = cells[pos] if 0 <= pos < len(cells) else cells[0]
                return r, col, sheet
            if not isinstance(f.ref, int):
                return None
            r = next((r for r in A.rows if r.row == f.ref), None)
            col, field_ = 'B', 'tam'
            if '(kısa)' in f.msg:
                col, field_ = 'C', 'kisa'
            elif '(kaynakça)' in f.msg:
                col, field_ = 'D', 'kay'
            elif f.cat == 'Dosya bağlantısı':
                col, field_ = 'F', None
            # kaynak bulguları kaynağın ilk satırına bağlıdır; o hücre boşsa aynı kaynağın ilgili sütunu dolu satırına gidilir
            if r is not None and field_ and not getattr(r, field_).text.strip() and r.source is not None:
                r = next((x for x in r.source.rows if getattr(x, field_).text.strip()), r)
            return (r.row if r else f.ref), col, (r.sheet if r else '')
        return None

    def goto_excel(self):
        it = self.current
        tgt = self._excel_target(it) if it is not None else None
        if tgt is None:
            return
        row, col, sheet = tgt
        self._excel_cell(row, col, sheet)

    def _excel_cell(self, row, col, sheet=None):
        if sheet is None:
            sheet = self.A.rows[0].sheet if self.A is not None and self.A.rows else ''
        ok, msg = wordlink.available()
        if not ok:
            QMessageBox.information(self, 'Excel bağlantısı', msg)
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            addr = wordlink.goto_cell(self.xlsx, sheet, row, col)
            self.status.showMessage(f'Excel’de {sheet + " › " if sheet else ""}{addr} hücresi seçildi.', 10000)
        except wordlink.WordLinkError as e:
            QMessageBox.information(self, 'Excel bağlantısı', str(e))
        except Exception as e:
            QMessageBox.warning(self, 'Excel bağlantısı', f'Excel’e ulaşılamadı: {e}')
        finally:
            QApplication.restoreOverrideCursor()

    # ------------------------------------------------------------------ temalar
    def theme_colors(self, name):
        return self.custom_theme if name == CUSTOM else THEMES.get(name, THEMES[DEFAULT_THEME])

    def apply_theme(self, name, save=True):
        if name not in THEMES and name != CUSTOM:
            name = DEFAULT_THEME
        t = self.theme_colors(name)
        QApplication.instance().setPalette(palette_for(t))
        c = colors_for(t)
        mdl.set_colors(c)
        self.theme_c = c
        self.paths_lbl.setStyleSheet(f'color:{c["mute"]};padding-right:8px')
        self.credit_lbl.setStyleSheet(f'color:{c["mute"]}')
        self.copy_lbl.setStyleSheet(f'color:{c["ok"]}')
        self.viewer.set_colors(c)
        if self.current is None:
            self.detail.setHtml(welcome_html())
        self.theme_name = name
        for a in self.theme_group.actions():
            a.setChecked(a.text() == name)
        if save:
            self.settings.setValue('theme', name)
            self._state_timer.start(800)
        if self.current is not None and self.A is not None:
            self._show_item(self.current)

    def next_theme(self):
        names = list(THEMES) + [CUSTOM]
        cur = getattr(self, 'theme_name', DEFAULT_THEME)
        i = names.index(cur) if cur in names else 0
        self.apply_theme(names[(i + 1) % len(names)])
        self.status.showMessage(f'Tema: {self.theme_name}', 2500)

    def edit_custom_theme(self):
        d = QDialog(self)
        d.setWindowTitle('Özel Tema')
        form = QFormLayout(d)
        work = dict(self.custom_theme)
        btns = {}
        old = dict(self.custom_theme)
        prev_name = getattr(self, 'theme_name', DEFAULT_THEME)

        def paint(k):
            btns[k].setStyleSheet(f'background:{work[k]};min-width:90px;min-height:22px;border:1px solid #888')

        def pick(k):
            c = QColorDialog.getColor(QColor(work[k]), d, 'Renk seç')
            if c.isValid():
                work[k] = c.name()
                paint(k)
                self.custom_theme = dict(work)
                self.apply_theme(CUSTOM, save=False)
        for k, label in EDITABLE_ROLES:
            b = QPushButton('')
            b.clicked.connect(lambda _=False, k=k: pick(k))
            btns[k] = b
            paint(k)
            form.addRow(label, b)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(d.accept)
        bb.rejected.connect(d.reject)
        form.addRow(bb)
        if d.exec() == QDialog.Accepted:
            self.custom_theme = dict(work)
            self.settings.setValue('custom_theme', json.dumps(self.custom_theme))
            self.apply_theme(CUSTOM)
        else:
            self.custom_theme = old
            self.apply_theme(prev_name, save=False)

    # ------------------------------------------------------------------ düzenler
    def set_layout(self, mode):
        if mode == 'savunma':
            # panel genişlikleri kullanıcının ayarladığı gibi kalır (eskiden sol panel pencerenin %42'sine büyütülüyordu)
            self.dock_atlas.show()
            self.dock_atlas.raise_()
            self.dock_source.show()
            self.act_def_layout.setChecked(True)
            self.atlas_search.setFocus()
        else:
            self.dock_findings.show()
            self.dock_findings.raise_()
            self.act_audit_layout.setChecked(True)

    # ------------------------------------------------------------------ Dipnot Atlası
    def refresh_atlas(self):
        if self.A is None:
            return
        term = search_fold(self.atlas_search.text().strip())
        by_num = {it.ref: it for it in self.items if it.kind == 'dipnot'}
        cur = self.atlas.currentItem().data(0, Qt.UserRole) if self.atlas.currentItem() else None
        self.atlas.blockSignals(True)
        self.atlas.setUpdatesEnabled(False)
        self.atlas.clear()
        shown = 0
        reselect = None
        for fn in self.A.doc.footnotes:
            it = by_num.get(fn.num)
            srcs = it.sources if it else []
            src_txt = '; '.join((s.kisa.text or s.kay.text)[:60] for s, loc, form in srcs)
            pages = '; '.join(loc.replace('s. ', '') for s, loc, form in srcs if loc)
            if term:
                if term.isdigit():
                    if not str(fn.num).startswith(term):
                        continue
                elif term not in search_fold(fn.rt.text) and term not in search_fold(src_txt) and term not in search_fold(fn.heading):
                    continue
            row = QTreeWidgetItem([str(fn.num), fn.rt.text.strip(), src_txt, pages, fn.heading])
            row.setData(0, Qt.UserRole, fn.num)
            row.setTextAlignment(0, Qt.AlignRight | Qt.AlignVCenter)
            lvl = it.level if it else 'ok'
            row.setIcon(0, self.icons['done'] if (it and it.findings and self.is_reviewed(it)) else self.icons.get(lvl, self.icons['ok']))
            row.setToolTip(1, fn.rt.text.strip())
            if it and it.findings:
                row.setToolTip(0, '\n'.join(f'{f.cat}: {f.msg}' for f in it.findings[:8]))
            self.atlas.addTopLevelItem(row)
            shown += 1
            if cur == fn.num:
                reselect = row
        self.atlas.setUpdatesEnabled(True)
        self.atlas.blockSignals(False)
        self.atlas_count.setText(f'{shown} / {len(self.A.doc.footnotes)}')
        if reselect:
            self.atlas.setCurrentItem(reselect)

    def _atlas_selected(self, cur, prev):
        if cur is None or self.A is None:
            return
        num = cur.data(0, Qt.UserRole)
        it = next((x for x in self.items if x.kind == 'dipnot' and x.ref == num), None)
        if it:
            self._show_item(it)

    def goto_number(self):
        if self.A is None:
            return
        n, ok = QInputDialog.getInt(self, 'Dipnota git', 'Dipnot numarası:', 1, 1, max(1, len(self.A.doc.footnotes)))
        if ok:
            self.set_layout('savunma')
            self.atlas_search.blockSignals(True)
            self.atlas_search.clear()
            self.atlas_search.blockSignals(False)
            self.refresh_atlas()
            for i in range(self.atlas.topLevelItemCount()):
                r = self.atlas.topLevelItem(i)
                if r.data(0, Qt.UserRole) == n:
                    self.atlas.setCurrentItem(r)
                    self.atlas.scrollToItem(r, QAbstractItemView.PositionAtCenter)
                    break

    # ------------------------------------------------------------------ Word
    def goto_word(self, target='ref'):
        it = self.current
        if it is None or self.A is None or it.kind not in ('dipnot', 'govde', 'wbib', 'eski'):
            return
        ok, msg = wordlink.available()
        if not ok:
            QMessageBox.information(self, 'Word bağlantısı', msg)
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            if it.kind == 'dipnot':
                fn = self.A.doc.footnotes[it.ref - 1]
                adj, phys, note = wordlink.goto_footnote(self.docx, fn.num, fn.rt.text, target)
                what = f'{fn.num}. dipnot' + (' metni' if target == 'text' else '')
            elif it.kind in ('wbib', 'eski'):
                # tezin KAYNAKÇA bölümündeki girdi: metninin başıyla bulunur
                b = self.A.doc.bib[it.ref] if it.kind == 'wbib' else it.ref
                adj, phys, note = wordlink.goto_text(self.docx, b.rt.text[:80], from_end=True, paragraph=True)
                what = (f'Kaynakçanın {it.ref + 1}. girdisi' if it.kind == 'wbib' else 'Kaynakça girdisi')
            else:
                p = self.A.doc.body[it.ref]
                a0 = min([a for f in it.findings for a, b in f.spans] or [0])
                stops = [pos for pos, n in p.fn_pos if pos > a0] + [len(p.rt.text)]
                snippet = p.rt.text[a0:min(stops)][:80]
                if len(snippet.strip()) < 12:
                    first = [pos for pos, n in p.fn_pos] + [len(p.rt.text)]
                    snippet = p.rt.text[:min(first)][:80]
                adj, phys, note = wordlink.goto_text(self.docx, snippet)
                what = f'Paragraf {it.ref + 1}'
            pg = ''
            if adj:
                pg = f' — Word’de {adj}. sayfa' + (f' (belgenin {phys}. sayfası)' if phys and phys != adj else '')
            self.status.showMessage(f'{what} Word’de seçildi{pg}. {note}', 10000)
        except wordlink.WordLinkError as e:
            QMessageBox.information(self, 'Word bağlantısı', str(e))
        except Exception as e:
            QMessageBox.warning(self, 'Word bağlantısı', f'Word’e ulaşılamadı: {e}')
        finally:
            QApplication.restoreOverrideCursor()

    # ------------------------------------------------------------------ kopyalama
    def copy_fixed(self):
        rt = self.current_fixed
        if rt is None:
            return
        from ..common import curly
        rt = curly(rt)
        font, pt = self.A.styles.get(self.current_style, ('Times New Roman', 12.0))
        body = rt.to_html()
        frag = f'<span style="font-family:\'{font}\';font-size:{pt:g}pt">{body}</span>'
        md = QMimeData()
        md.setHtml(f'<html><body><!--StartFragment-->{frag}<!--EndFragment--></body></html>')
        md.setText(rt.text)
        QApplication.clipboard().setMimeData(md)
        self.copy_lbl.setText(f'Kopyalandı ({font} {pt:g} pt, italikler korunarak) — Word’de Ctrl+V')

    # ------------------------------------------------------------------ izleme
    def _watch_toggled(self, on):
        self.settings.setValue('watch', 'true' if on else 'false')
        self._watch()

    def _watch(self):
        files = self.watcher.files()
        if files:
            self.watcher.removePaths(files)
        if self.act_watch.isChecked():
            for p in (self.docx, self.xlsx):
                if p and os.path.exists(p):
                    self.watcher.addPath(p)

    def _file_changed(self, path):
        # Word/Excel kaydederken dosyayı yeniden oluşturur; izlemeyi tazele
        QTimer.singleShot(500, self._watch)
        self.status.showMessage(f'{os.path.basename(path)} değişti, yeniden taranacak…')
        self._rescan_timer.start(2500)

    def _auto_rescan(self):
        if self._thread is None:
            self.scan()
        else:
            self._rescan_timer.start(2000)

    # ------------------------------------------------------------------ dışa aktarım
    def _need(self):
        if self.A is None:
            QMessageBox.information(self, 'Önce tarayın', 'Dışa aktarmadan önce bir tarama yapın.')
            return False
        return True

    def _export_failed(self, p, e):
        if isinstance(e, PermissionError):
            why = 'Dosya başka bir programda (Word / Excel / tarayıcı) açık olabilir; kapatıp yeniden deneyin.'
        else:
            why = traceback.format_exc()[-1500:]
        QMessageBox.warning(self, 'Dışa aktarılamadı', f'{p}\n\nkaydedilemedi. {why}')

    def export_html(self):
        if not self._need():
            return
        p, _ = QFileSystemDialog(self, 'HTML rapor', 'Tez_Denetim_Raporu.html', 'HTML (*.html)')
        if p:
            from ..report import build_report
            meta = f'{os.path.basename(self.docx)} · {os.path.basename(self.xlsx)}'
            try:
                build_report(self.A, p, meta, self.A.styles, self.hidden_findings)
            except Exception as e:
                self._export_failed(p, e)
                return
            QDesktopServices.openUrl(QUrl.fromLocalFile(p))

    def export_xlsx(self):
        if not self._need():
            return
        p, _ = QFileSystemDialog(self, 'Excel', 'Kaynak_Kutugu.xlsx', 'Excel (*.xlsx)')
        if p:
            from ..export import export_xlsx
            try:
                export_xlsx(self.A, p, self.hidden_findings)
            except Exception as e:
                self._export_failed(p, e)
                return
            self.status.showMessage(f'Kaydedildi: {p}', 8000)

    def export_bib(self):
        if not self._need():
            return
        p, _ = QFileSystemDialog(self, 'Kaynakça', 'Kaynakca.docx', 'Word (*.docx)')
        if p:
            from ..kaynakca import export_docx
            try:
                export_docx(self.A.bibliography, self.docx, p)
            except Exception as e:
                self._export_failed(p, e)
                return
            self.status.showMessage(f'Kaydedildi: {p}', 8000)

    # ------------------------------------------------------------------ çalışma durumu
    def is_reviewed(self, it):
        keys = getattr(it, 'fkeys', None)
        return bool(keys) and all(k in self.wstate.reviewed for k in keys)

    def toggle_reviewed(self, checked=None):
        it = self.current
        if it is None or not getattr(it, 'fkeys', None):
            return
        on = not self.is_reviewed(it)
        self.wstate.mark(it.fkeys, on)
        self.save_state()
        self._update_progress()
        if on:
            nxt = self._next_tree_item()
            self.refresh_tree()
            self.refresh_atlas()
            if nxt is not None:
                self._select_key(nxt)
        else:
            self.refresh_tree()
            self.refresh_atlas()
        self.review_btn.setChecked(self.is_reviewed(it) if self.current is it else False)

    def _next_tree_item(self):
        cur = self.tree.currentItem()
        if cur is None:
            return None
        below = self.tree.itemBelow(cur)
        while below is not None and below.data(0, Qt.UserRole) is None:
            below = self.tree.itemBelow(below)
        return getattr(below.data(0, Qt.UserRole), 'key', None) if below is not None else None

    def _select_key(self, key):
        for i in range(self.tree.topLevelItemCount()):
            g = self.tree.topLevelItem(i)
            for j in range(g.childCount()):
                c = g.child(j)
                if getattr(c.data(0, Qt.UserRole), 'key', None) == key:
                    self.tree.setCurrentItem(c)
                    self.tree.scrollToItem(c)
                    return True
        return False

    def _restore(self, key):
        if not key or not self.items:
            return
        if self._select_key(key):
            return
        it = next((x for x in self.items if getattr(x, 'key', None) == key), None)
        if it is not None:
            self._show_item(it)

    def _update_progress(self):
        if not self.items:
            self.progress_lbl.setText('')
            return
        with_f = [it for it in self.items if it.findings]
        done = sum(1 for it in with_f if self.is_reviewed(it))
        self.progress_lbl.setText(f'İncelenen: {done} / {len(with_f)} kayıt   ')

    def load_state(self):
        self.state_path = state_path_for(self.docx)
        if self.state_path and os.path.exists(self.state_path):
            self.wstate.load(self.state_path)
            self.viewer.offsets.update(self.wstate.offsets)
            if self.wstate.custom_theme:
                self.custom_theme = self.wstate.custom_theme

    def save_state(self):
        if not self.state_path:
            return
        self.wstate.offsets.update(self.viewer.offsets)
        self.wstate.theme = getattr(self, 'theme_name', None)
        self.wstate.custom_theme = getattr(self, 'custom_theme', None)
        if not self.wstate.save(self.state_path):
            self.status.showMessage('Çalışma durumu kaydedilemedi (klasör yazılamıyor olabilir).', 6000)

    def export_state(self):
        if not self.state_path:
            QMessageBox.information(self, 'Çalışma durumu', 'Önce tez dosyasını seçin.')
            return
        self.save_state()
        p, _ = QFileDialog.getSaveFileName(self, 'Çalışma durumunu dışa aktar',
                                           os.path.join(os.path.expanduser('~'), os.path.basename(self.state_path)),
                                           'Tez Denetçi durumu (*.tezdenetci.json *.json)')
        if p:
            import shutil
            shutil.copyfile(self.state_path, p)
            self.status.showMessage(f'Dışa aktarıldı: {p}', 8000)

    def import_state(self):
        p, _ = QFileDialog.getOpenFileName(self, 'Çalışma durumunu içe aktar', os.path.expanduser('~'),
                                           'Tez Denetçi durumu (*.tezdenetci.json *.json)')
        if not p:
            return
        d = WorkState.read(p)
        if d is None:
            QMessageBox.warning(self, 'Çalışma durumu', 'Bu dosya bir Tez Denetçi çalışma durumu değil.')
            return
        before = len(self.wstate.reviewed)
        self.wstate.merge(d)
        self.viewer.offsets.update(self.wstate.offsets)
        self.save_state()
        if self.items:
            self._apply_dismissals()
        self.refresh_tree()
        self.refresh_atlas()
        self._update_progress()
        self._restore(self.wstate.last)
        self.status.showMessage(f'İçe aktarıldı ({d.get("machine", "?")} bilgisayarından): '
                                f'{len(self.wstate.reviewed) - before} yeni işaret eklendi.', 10000)

    def show_state_path(self):
        QMessageBox.information(self, 'Çalışma durumu dosyası',
                                (self.state_path or '(tez seçilmedi)') +
                                '\n\nTez bir bulut klasöründeyse (Google Drive, OneDrive…) bu dosya da onunla birlikte '
                                'eşitlenir; öbür bilgisayarda kaldığınız yerden devam edersiniz. Elle taşımak için '
                                'Dosya › Çalışma durumunu dışa / içe aktar.')

    def _save_offset(self, key, val):
        self.settings.setValue('offsets', json.dumps(self.viewer.offsets, ensure_ascii=False))
        self._state_timer.start(800)

    def show_manual(self, anchor=None):
        from .manual import ManualDialog
        if getattr(self, '_manual', None) is None:
            self._manual = ManualDialog(self)
        self._manual.show()
        self._manual.raise_()
        if anchor:
            self._manual.go(anchor)

    def show_help(self):
        QMessageBox.information(self, 'Kullanım', HELP)

    def closeEvent(self, e):
        if self._thread is not None:
            # çalışan QThread yok edilirse Qt programı çökertir: taramanın bitmesini bekle, sonucu yok say
            self.status.showMessage('Tarama bitiriliyor…')
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                self._worker.finished.disconnect()
                self._worker.failed.disconnect()
                self._worker.progress.disconnect()
                self._end_thread()
            finally:
                QApplication.restoreOverrideCursor()
        self.save_state()
        self.settings.setValue('geometry', self.saveGeometry())
        self.settings.setValue('state', self.saveState())
        super().closeEvent(e)


def QFileSystemDialog(parent, title, name, flt):
    start = os.path.join(os.path.dirname(parent.docx or os.path.expanduser('~')), name)
    return QFileDialog.getSaveFileName(parent, title, start, flt)


def welcome_html():
    from .. import APP_NAME, AUTHOR
    return mdl.CSS + f"""<div style="padding:16px">
<h2 style="font-family:Georgia">{APP_NAME}</h2>
<p class="cat"><i>{APP_NAME}, {AUTHOR} tarafından akademik çalışmalara yardımcı olmak amacıyla tasarlanmıştır.</i></p>
<p>1. <b>Tez (.docx)</b>, <b>Bilgiler Listesi (.xlsx)</b> ve <b>Kaynak klasörü</b>nü seçin.<br>
2. <b>Tara</b> (F5). “Otomatik izle” açıkken Word’de her kaydedişte kendiliğinden yeniden tarar.<br>
3. Soldan bir bulgu seçin: ortada vurgulu metin ve olması gereken; sağda kaynak, atıf yapılan sayfada açılır.<br>
4. <b>Doğrusunu kopyala</b> (Ctrl+Shift+C) → Word’de Ctrl+V. Yazı tipi ve punto tezin kendi biçeminden alınır.<br>
5. <b>Word’de göster</b> (Ctrl+Shift+W) açık Word belgesinde ilgili dipnota gider.<br>
6. İncelediğiniz kaydı <b>Ctrl+D</b> ile işaretleyin; sıradakine geçilir.<br>
7. <b>Dipnot Atlası</b> (F9): bütün dipnotların listesi; tıklayınca kaynak ilgili sayfada açılır.</p>
<p class="cat">Ayrıntılı anlatım: <b>Yardım › Kullanım Kılavuzu</b> (F1). Uygulama metni değiştirmez; düzeltmeyi Word’de siz yaparsınız.</p></div>"""

HELP = '''F5 — Yeniden tara
Ctrl+F — Ara
Ctrl+G — Dipnot numarasına git
Ctrl+Shift+C — Seçili kaydın doğrusunu kopyala
Ctrl+Shift+W — Açık Word belgesinde ilgili dipnota / paragrafa git
Ctrl+Shift+K — Word’de tezin KAYNAKÇA bölümündeki ilgili girdiye git
Ctrl+Shift+E — Bilgiler listesinde ilgili satıra / hücreye git (Excel)
Ctrl+Shift+L — Bu kaydın KAYNAK GÖSTER köprüsünü şimdi dene (yeniden taramadan)
Ctrl+Del — Bulguyu kaldır (hata değil); ayrıntı panelindeki “geri al” ile geri gelir
Alt+← / Alt+→ — Bulgunun ilgilendirdiği önceki / sonraki dipnot
F1 — Kullanım kılavuzu
F8 — Bulgular görünümü · F9 — Dipnot Atlası görünümü (bütün dipnotlar)
Ctrl+T — Sıradaki tema
Ctrl+D — İncelendi olarak işaretle ve sıradakine geç (tekrar basınca geri alır)
↑ / ↓ — Listede gezin

Kaynak panelinde “Basılı s.” dipnottaki sayfa numarasıdır. PDF sayfası = basılı sayfa − kayma.
Kayma makalenin sayfa aralığından ya da PDF’teki sayfa numaralarından tahmin edilir. Yanlışsa PDF’te doğru
sayfaya gelin, o sayfanın basılı numarasını “Basılı s.” kutusuna yazıp “Kaymayı buradan hesapla”ya basın;
o kaynak için hatırlanır. “PDF s.” PDF dosyasının kendi sayfa sırasıdır.

Panelleri sürükleyerek yerleştirebilir, başlıklarından çift tıklayıp ayrı pencereye alabilirsiniz.'''
