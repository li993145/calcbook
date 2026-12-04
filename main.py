# -*- coding: utf-8 -*-
"""工程量计算书 —— 桌面主界面"""

import sys, os, json, time, datetime, uuid, ctypes, re, tempfile, traceback, shutil
from decimal import Decimal, ROUND_HALF_UP
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QSplitter,
    QTreeWidget, QTreeWidgetItem, QTableWidget, QTableWidgetItem, QTabWidget,
    QToolBar, QAction, QPushButton, QLineEdit, QLabel, QFileDialog,
    QMessageBox, QInputDialog, QMenu, QTextEdit, QDialog, QFormLayout,
    QDialogButtonBox, QHeaderView, QAbstractItemView, QStatusBar, QFrame,
    QDoubleSpinBox, QComboBox, QToolButton, QShortcut, QStyledItemDelegate,
    QGridLayout, QRadioButton, QButtonGroup, QColorDialog, QSizePolicy,
    QAbstractItemDelegate, QAbstractButton, QCheckBox, QStyle,
    QStyleOptionViewItem, QStyleOptionButton, QListWidget, QListWidgetItem,
    QScrollArea, QGroupBox, QSpinBox, QFontComboBox
)
from PyQt5.QtCore import (Qt, QSettings, QMimeData, QEvent, QTimer, QUrl, QRectF, QPointF,
                          QPoint, QSizeF, QRect, pyqtSignal, QObject, QItemSelectionModel,
                          QItemSelection, QByteArray)
from PyQt5.QtGui import (QFont, QFontMetrics, QFontDatabase, QColor, QKeySequence,
                         QIcon, QTextCursor, QDesktopServices, QPixmap, QPainter,
                         QPen, QBrush, QPalette, QCursor)

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
from core.model import (Project, Section, Row, DEFAULT_LEVELS, new_id,
                        column_letters, unit_level_section, cell_display_text,
                        cell_source_text, cell_formula_text, NON_CALC_COLUMNS)
from core.exporter import export_xlsx
from core.units import (UNIT_LIST, UNIT_GROUPS, INTEGER_UNITS, REBAR_CONSTANTS,
                        precision_for_unit, section_precision, fmt_const, fmt_num)
from ui_ribbon import RibbonWidget, TitleStrip
from ui_printpreview import PrintPreviewPane
from ui_sortfilter import fill_series
from core.highlighter import FormulaHighlighter, compute_runs, FCOLOR
from ui_options import (DEFAULT_OPTIONS, OptionConfigDialog, ProjectOptionsDialog,
                        check_password, merged_options)
from ui_report import ReportViewerDialog
from ui_drawing import (encode_img, decode_img, capture_region, img_size,
                        ImageViewerDialog, PreviewPanel)
from core import updater
from ui_update import CheckProgressDialog, UpdateDialog

APP_NAME = "工程量计算书"
# 本表内部复制/剪切的结构化剪贴板格式（多行整行复制 → 粘到任意位置插入行，不覆盖已有数据）
CB_ROWS_MIME = 'application/x-calcbook-rows'
APP_VER = "5.2"
FILE_EXT = '.gcls'          # 工程文件后缀（内容仍是 JSON，便于排查与迁移）
# V3.7.3：表格最大行列数与 WPS 表格一致（1048576 行 × 16384 列）
MAX_ROWS = 1048576
MAX_COLS = 16384
# V4.1：一次拖动填充最多自动追加的行数（防止拖到屏幕外时生成海量空行）
MAX_FILL_NEW_ROWS = 500
# V3.6.1：备份默认放到固定目录，不再跟随工程文件所在目录；启动时自动创建。
DEFAULT_BACKUP_DIR = r'D:\手算工程量计算书\bak'

# ---- 工程文件关联（让资源管理器把 .gcls 显示成软件图标）----
ASSOC_PROGID = 'CalcBook.Project'
ASSOC_DESC = '工程量计算书工程文件'

# ---- 错误日志：打包成 exe 后没有控制台，异常写到这里便于排查 ----
LOG_FILE = os.path.join(tempfile.gettempdir(), 'calcbook_error.log')

# ---- 对话框按钮中文化：Qt 未加载中文翻译时，标准按钮会显示英文 ----
_DIALOG_BUTTON_TEXT = {
    'ok': '确定', 'cancel': '取消', 'yes': '是', 'no': '否',
    'close': '关闭', 'apply': '应用', 'save': '保存',
    'discard': '放弃', 'reset': '重置', 'help': '帮助',
}


def localize_dialog_buttons(dialog):
    """把对话框里的 OK / Cancel 等标准按钮文字统一改成中文。"""
    try:
        for btn in dialog.findChildren(QAbstractButton):
            text = btn.text()
            key = text.replace('&', '').replace('...', '').replace('…', '').strip().lower()
            zh = _DIALOG_BUTTON_TEXT.get(key)
            if zh and zh != text:
                btn.setText(zh)
    except Exception:
        pass


class DialogButtonI18nFilter(QObject):
    """应用级过滤器：任何弹窗显示时都把英文标准按钮换成中文。"""

    def eventFilter(self, obj, ev):
        if ev.type() == QEvent.Show and isinstance(obj, QDialog):
            localize_dialog_buttons(obj)
            # V3.6.0：部分弹窗尺寸偏小、内容显示不全。按内容尺寸兜底放大一次，
            # 不覆盖已经显式设置更大的对话框。
            try:
                hint = obj.sizeHint()
                if hint.isValid() and (obj.width() < hint.width()
                                       or obj.height() < hint.height()):
                    obj.resize(max(obj.width(), hint.width()),
                               max(obj.height(), hint.height()))
            except Exception:
                pass
            # 少数对话框（QInputDialog 等）显示后还会补建按钮，下一轮事件再刷一次
            QTimer.singleShot(0, lambda dlg=obj: localize_dialog_buttons(dlg))
        return super().eventFilter(obj, ev)


def log_exception(tag=''):
    """把当前异常写入日志。用于“绝不能让异常冒到 Qt 事件循环”的槽函数。"""
    try:
        import traceback
        with open(LOG_FILE, 'a', encoding='utf-8') as f:
            f.write('\n[%s] %s\n' % (time.strftime('%Y-%m-%d %H:%M:%S'), tag))
            traceback.print_exc(file=f)
    except Exception:
        pass


def current_exe():
    """打包后返回 exe 全路径；源码运行时返回空串（不写注册表）。"""
    if getattr(sys, 'frozen', False):
        return os.path.abspath(sys.executable)
    return ''


def register_file_assoc():
    """把 .gcls 关联到本程序：默认图标 = 独立文件图标，双击 = 用本程序打开。

    只写 HKCU，不需要管理员权限。返回 (是否成功, 附加信息)。
    """
    exe = current_exe()
    if not exe:
        return False, '当前是以源码方式运行，文件关联只在打包后的 exe 中生效。'
    try:
        import winreg

        def set_val(path, name, value):
            with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, path, 0,
                                    winreg.KEY_SET_VALUE) as k:
                winreg.SetValueEx(k, name, 0, winreg.REG_SZ, value)

        set_val(r'Software\Classes\%s' % FILE_EXT, '', ASSOC_PROGID)
        set_val(r'Software\Classes\%s' % FILE_EXT, 'Content Type', 'application/x-calcbook')
        set_val(r'Software\Classes\%s' % ASSOC_PROGID, '', ASSOC_DESC)
        set_val(r'Software\Classes\%s\DefaultIcon' % ASSOC_PROGID, '', file_icon_path())
        set_val(r'Software\Classes\%s\shell\open\command' % ASSOC_PROGID, '',
                '"%s" "%%1"' % exe)
        # 通知资源管理器：关联变了，刷新图标
        try:
            ctypes.windll.shell32.SHChangeNotify(0x08000000, 0x0000, None, None)
        except Exception:
            pass
        return True, exe
    except Exception as e:
        return False, str(e)


def file_icon_path():
    """工程文件（.gcls）专用图标的稳定路径。

    onefile exe 每次运行解压到临时目录，路径会变；把随包的 calcbook_file.ico
    复制到 %LOCALAPPDATA%\\CalcBook\\ 下做注册表 DefaultIcon 的稳定指向。
    """
    base = os.path.join(os.environ.get('LOCALAPPDATA') or os.path.expanduser('~'),
                        'CalcBook')
    dst = os.path.join(base, 'calcbook_file.ico')
    src = os.path.join(getattr(sys, '_MEIPASS', HERE), 'calcbook_file.ico')
    try:
        if os.path.exists(src) and (not os.path.exists(dst) or
                                    os.path.getsize(dst) != os.path.getsize(src)):
            os.makedirs(base, exist_ok=True)
            shutil.copyfile(src, dst)
    except Exception:
        pass
    return dst


def assoc_needs_update():
    """注册表里的图标指向是否与当前 exe 不一致（换目录后需要重新注册）。"""
    exe = current_exe()
    if not exe:
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r'Software\Classes\%s\DefaultIcon' % ASSOC_PROGID) as k:
            val, _ = winreg.QueryValueEx(k, '')
        return os.path.normcase(val.split(',')[0]) != os.path.normcase(file_icon_path())
    except Exception:
        return True

DEFAULT_PAPER = {'name': 'A4', 'w': 210.0, 'h': 297.0}   # 单位 mm

# 行底色快捷色板（右键行号“本行底色”用）
ROW_FILL_PRESETS = [('黄色', '#FFF2A8'), ('绿色', '#DDF3D6'), ('蓝色', '#DCE9F7'),
                    ('粉色', '#FADEE6'), ('灰色', '#ECECEC')]


def make_settings():
    """用户设置对象。

    自动化测试 / 沙箱环境可用环境变量 CALCBOOK_SETTINGS_FILE 指定一个独立文件，
    免得脚本把用户真实的偏好（面板宽度、上次工程、最近文件列表）写脏。
    """
    path = (os.environ.get('CALCBOOK_SETTINGS_FILE') or '').strip()
    if path:
        try:
            return QSettings(path, QSettings.IniFormat)
        except Exception:
            pass
    return QSettings('CalcBook', APP_NAME)


def screen_dpi():
    """屏幕逻辑 DPI（Qt 富文本排版用的 px 基准），取不到时按 96 处理。"""
    try:
        scr = QApplication.primaryScreen()
        dpi = float(scr.logicalDotsPerInch()) if scr is not None else 96.0
        return dpi if dpi > 0 else 96.0
    except Exception:
        return 96.0


def paper_of(report):
    """从报表设置里取纸张（mm），兼容旧工程（无 paper 或为字符串）。"""
    p = (report or {}).get('paper')
    if isinstance(p, dict):
        try:
            return {'name': str(p.get('name') or 'A4'),
                    'w': float(p.get('w') or 210.0),
                    'h': float(p.get('h') or 297.0)}
        except (TypeError, ValueError):
            return dict(DEFAULT_PAPER)
    if isinstance(p, str) and p.strip():
        return paper_by_name(p.strip())
    return dict(DEFAULT_PAPER)


def paper_by_name(name):
    """按名称取纸张尺寸（mm），未知名称回退 A4。"""
    key = (name or '').upper().replace(' ', '')
    table = {
        'A3': (297, 420), 'A4': (210, 297), 'A5': (148, 210), 'A6': (105, 148),
        'B4': (250, 353), 'B5': (176, 250), 'B6': (125, 176),
        'LETTER': (215.9, 279.4), 'LEGAL': (215.9, 355.6),
        'TABLOID': (279.4, 431.8), '16K': (184, 260), '8K': (260, 368),
        'C5': (162, 229), 'DL': (110, 220),
    }
    for k, (w, h) in table.items():
        if key.startswith(k):
            return {'name': name, 'w': float(w), 'h': float(h)}
    return dict(DEFAULT_PAPER, name=name or 'A4')


def system_paper_list():
    """系统打印机支持的纸张列表：[(名称, 宽mm, 高mm), ...]，按默认打印机优先去重。"""
    items, seen = [], set()
    try:
        from PyQt5.QtPrintSupport import QPrinterInfo
        from PyQt5.QtGui import QPageSize
        printers = []
        d = QPrinterInfo.defaultPrinter()
        if d is not None and d.printerName():
            printers.append(d)
        printers.extend(QPrinterInfo.availablePrinters())
        for pi in printers:
            try:
                sizes = pi.supportedPageSizes()
            except Exception:
                sizes = []
            for ps in sizes:
                try:
                    sz = ps.size(QPageSize.Millimeter)
                    name = ps.name() or '%0.0f×%0.0f' % (sz.width(), sz.height())
                    w, h = round(sz.width(), 1), round(sz.height(), 1)
                except Exception:
                    continue
                if w <= 0 or h <= 0:
                    continue
                key = (w, h)
                if key in seen:
                    continue
                seen.add(key)
                items.append((name, w, h))
            if items:
                break       # 取默认打印机支持的纸张即可，避免列表过长
    except Exception:
        items = []
    if not items:
        items = [('A4', 210.0, 297.0), ('A3', 297.0, 420.0),
                 ('B5', 176.0, 250.0), ('Letter', 215.9, 279.4)]
    # 去掉驱动里的“自定义大小”等占位项，常用纸型排前面
    items = [x for x in items if '自定义' not in x[0] and 'custom' not in x[0].lower()]
    ORDER = ['A4', 'A3', 'A5', 'A6', 'B5', 'B4', '16K', '8K', 'LETTER', 'LEGAL']

    def rank(item):
        up = item[0].upper()
        for i, k in enumerate(ORDER):
            if up.startswith(k):
                return i
        return len(ORDER)
    items = sorted(items, key=rank)      # 稳定排序，同级别保持驱动原顺序
    return items

# 默认列（实际以 self._cols() 为准，此处仅作参考/回退）
COLUMNS = [
    ('code', '编号', 120),
    ('name', '项目名称', 200),
    ('part', '部位', 130),
    ('formula', '计算公式', 480),
    ('unit', '单位', 60),
    ('value', '工程量', 100),
    ('remark', '备注', 160),
    ('no_count', '不计', 50),
]


# ===== 工程符号 =====
# V3.6.1：钢筋等级符号改用 TssdEng（探索者）字体里的国标制图符号。
# TssdEng 把四级钢筋符号放在 Windows 私用区（EUDC）：
#   U+E000 一级 HPB300（光圆，圆圈+竖线）
#   U+E001 二级 HRB335（下加一横）
#   U+E002 三级 HRB400（圈内双竖、下加一横）
#   U+E003 四级 HRB500（圈内双竖、上下加横）
# 原来面板里手绘的「圆圈+竖线+N 条横线」不是正规工程符号，已删除；
# 若本机找不到 tssdeng 字体，特殊符号面板会整组隐藏钢筋符号。
TSSD_REBAR_CHARS = [
    ('\ue000', '一级钢 HPB300（光圆钢筋，TssdEng 标准符号）', 1, '一级'),
    ('\ue001', '二级钢 HRB335（TssdEng 标准符号）', 2, '二级'),
    ('\ue002', '三级钢 HRB400（TssdEng 标准符号）', 3, '三级'),
    ('\ue003', '四级钢 HRB500（TssdEng 标准符号）', 4, '四级'),
]
# 这些私用区字符在公式里当规格说明忽略（见 core/formula.py）
TSSD_REBAR_PUA = ''.join(c for c, _, _, _ in TSSD_REBAR_CHARS)
_TSSD_FONT_FAMILY = None     # None=未检测；''=检测过但本机没有；str=可用家族名


def tssd_font_family():
    """返回可显示 TssdEng 钢筋符号的 QFont 家族名；本机没有则返回 None。"""
    global _TSSD_FONT_FAMILY
    if _TSSD_FONT_FAMILY is not None:
        return _TSSD_FONT_FAMILY or None
    base = getattr(sys, '_MEIPASS', HERE)
    candidates = [os.path.join(base, 'assets', 'TssdEng.ttf'),
                  os.path.join(HERE, 'assets', 'TssdEng.ttf')]
    windir = os.environ.get('WINDIR') or r'C:\Windows'
    for n in ('TssdEng.tte', 'TssdEng.ttf', 'tssdeng.ttf'):
        candidates.append(os.path.join(windir, 'Fonts', n))
    for p in candidates:
        if not os.path.isfile(p):
            continue
        try:
            src = p
            if p.lower().endswith('.tte'):
                # Qt 按扩展名识别字体，复制成 .ttf 再加载
                src = os.path.join(tempfile.gettempdir(), 'calcbook_tssdeng.ttf')
                shutil.copyfile(p, src)
            fid = QFontDatabase.addApplicationFont(src)
            if fid >= 0:
                fams = QFontDatabase.applicationFontFamilies(fid)
                if fams:
                    _TSSD_FONT_FAMILY = fams[0]
                    return _TSSD_FONT_FAMILY
        except Exception:
            continue
    # 系统已注册 EUDC / TssdEng 家族时，默认字体回退也能显示这些私用区字符
    for fam in QFontDatabase().families():
        if 'eudc' in fam.lower() or 'tssd' in fam.lower():
            _TSSD_FONT_FAMILY = fam
            return fam
    _TSSD_FONT_FAMILY = ''
    return None


def tssd_rebar_pixmap(ch, family, size=32, color='#1f3864'):
    """把 TssdEng 字体的钢筋符号画成图标，供特殊符号面板按钮使用。"""
    pm = QPixmap(size, size)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    f = QFont(family)
    f.setPixelSize(int(size * 0.78))
    p.setFont(f)
    p.setPen(QColor(color))
    p.drawText(QRectF(0, 0, size, size), Qt.AlignCenter, ch)
    p.end()
    return pm


ENG_SYMBOLS = [
    ('×', '乘号'), ('÷', '除号'), ('π', '圆周率 3.14159'), ('²', '平方'),
    ('³', '立方'), ('@', '间距/常量'), ('±', '正负'), ('㎡', '平方米'),
    ('≤', '小于等于'), ('≥', '大于等于'), ('°', '度'), ('′', '分'),
    ('″', '秒'), ('∠', '角度'), ('⊥', '垂直'),
    ('√', '开平方：√9、√(3+4) 可直接计算'),
    ('D', '直径 D'), ('R', '半径 R'),
]


from PyQt5.QtCore import pyqtSignal

class FormulaEdit(QTextEdit):
    """公式输入框：文字实时同步到表格；Ctrl+Enter 写入当前行。"""
    text_changed = pyqtSignal(str)

    def __init__(self, on_apply=None):
        super().__init__()
        self.on_apply = on_apply
        self._ignore = False
        self.textChanged.connect(self._on_text_changed)

    def _on_text_changed(self):
        if not self._ignore:
            self.text_changed.emit(self.toPlainText())

    def setTextSilent(self, text):
        """静默设置文字（不触发回写信号）。"""
        self._ignore = True
        self.setPlainText(text)
        self._ignore = False

    def keyPressEvent(self, event):
        if event.matches(QKeySequence.InsertParagraphSeparator) and (event.modifiers() & Qt.ControlModifier):
            if self.on_apply:
                self.on_apply()
            return
        if event.key() == Qt.Key_Return and (event.modifiers() & Qt.ControlModifier):
            if self.on_apply:
                self.on_apply()
            return
        super().keyPressEvent(event)


class CellEditorFilter(QObject):
    """单元格编辑器的事件过滤器（V3.7.0）。

    负责两件在「选项配置 → 编辑辅助功能」里开关的事：

    * 符号即时翻译：* → ×、/ → ÷、+ → ＋、- → －、[] → {}（兼容 GBQ）；
    * 回车键效果：回车后光标向下换行，或向右移动一格。
    """

    def __init__(self, win, delegate=None, parent=None):
        super().__init__(parent)
        self.win = win
        self.delegate = delegate

    def _char_map(self):
        m = {}
        w = self.win
        try:
            if w.opt('mul_star'):
                m['*'] = '×'
            if w.opt('mul_div'):
                m['/'] = '÷'
            if w.opt('mul_plus'):
                m['+'] = '＋'
            if w.opt('mul_minus'):
                m['-'] = '－'
            if w.opt('bracket_gbq'):
                m['['] = '{'
                m[']'] = '}'
        except Exception:
            pass
        return m

    def eventFilter(self, obj, ev):
        if ev.type() == QEvent.KeyPress:
            try:
                # V3.7.5：Alt+Enter 在单元格内换行（插入真实换行符，多行显示）
                if (ev.key() in (Qt.Key_Return, Qt.Key_Enter)
                        and ev.modifiers() & Qt.AltModifier):
                    key = ''
                    try:
                        key = self.win.col_key(self.win.table.currentColumn())
                    except Exception:
                        pass
                    if key in ('value', 'unit', 'no_count', 'img'):
                        return True          # 这些列不支持换行，吞掉按键
                    if isinstance(obj, QLineEdit):
                        obj.insert('\n')
                        return True
                    return True
                if (ev.key() in (Qt.Key_Return, Qt.Key_Enter)
                        and not (ev.modifiers() & (Qt.ControlModifier | Qt.ShiftModifier))):
                    if self.win.opt('enter_dir', 'down') == 'right':
                        self._commit_and_move_right(obj)
                        return True
                m = self._char_map()
                ch = ev.text()
                if ch and len(ch) == 1 and ch in m and isinstance(obj, QLineEdit):
                    obj.insert(m[ch])
                    return True
            except Exception:
                pass
        return super().eventFilter(obj, ev)

    def _commit_and_move_right(self, editor):
        """提交当前编辑内容，然后把光标移到右边一格。"""
        view = self.win.table
        r, c = view.currentRow(), view.currentColumn()
        d = self.delegate
        try:
            if d is not None:
                d.commitData.emit(editor)
                d.closeEditor.emit(editor, QAbstractItemDelegate.NoHint)
        except Exception:
            pass
        QTimer.singleShot(0, lambda: self._move_right(r, c))

    def _move_right(self, r, c):
        view = self.win.table
        try:
            if c + 1 < view.columnCount():
                view.setCurrentCell(r, c + 1)
            else:
                nr = min(r + 1, max(0, view.rowCount() - 1))
                view.setCurrentCell(nr, 0)
        except Exception:
            pass


class PasteTableWidget(QTableWidget):
    """支持从 WPS/Excel 多行粘贴（TSV）的表格。

    V2.10.0 起还承担：填充柄拖动复制（自动序号）、格式刷鼠标交互。
    """

    def __init__(self, on_paste=None, on_insert=None, on_delete=None):
        super().__init__()
        self.on_paste = on_paste
        self.on_insert = on_insert
        self.on_delete = on_delete
        self.on_resize = None       # 窗口尺寸变化 → 主窗口重排列宽
        self.on_copy = None         # Ctrl+C → 主窗口按选中区域复制
        self.on_cut = None          # Ctrl+X → 主窗口剪切行
        self.on_escape = None       # Esc → 取消格式刷 / 填充预览
        self.on_fill_apply = None   # 填充柄松开 → (源rect, 目标rect)
        self.on_paint_apply = None  # 格式刷松开 → 目标rect
        self.on_edit_begin = None   # (index) 进入单元格编辑 → 冻结镜像让位（V3.2）
        self.on_enter_last = None   # 末尾行敲回车 → 自动追加新行（V3.3）
        # 填充柄 / 格式刷运行态
        self._fill_drag = None      # {'src':(r0,r1,c0,c1),'start':QPoint,'tgt':rect|None}
        self._paint_drag = None     # {'anchor':(r,c),'cur':(r,c)}
        self.paint_mode = False     # 格式刷已拾取、等待点击目标
        self.setMouseTracking(True)

    # ---------- 几何辅助 ----------
    def edit(self, index, trigger, event):
        """进入编辑前通知主窗口（冻结窗格镜像需要暂时让位，V3.2）。"""
        cb = getattr(self, 'on_edit_begin', None)
        if cb:
            try:
                cb(index)
            except Exception:
                pass
        return super().edit(index, trigger, event)

    def sel_rect(self):
        """当前选择的包围盒（连续时才有意义）：(r0,r1,c0,c1)；空返回 None。"""
        idxs = self.selectedIndexes()
        if not idxs:
            return None
        rows = {i.row() for i in idxs}
        cols = {i.column() for i in idxs}
        r0, r1 = min(rows), max(rows)
        c0, c1 = min(cols), max(cols)
        # 修正：c1 可能超出当前列数（全选角）——裁掉
        c1 = min(c1, self.columnCount() - 1)
        if len(idxs) != (r1 - r0 + 1) * (c1 - c0 + 1):
            return None             # 非矩形选择不支持填充
        return (r0, r1, c0, c1)

    def _handle_rect(self):
        """填充柄（选择区右下角 7×7px）。"""
        rect = self.sel_rect()
        if rect is None:
            return None
        r1, c1 = rect[1], rect[3]
        if r1 >= self.rowCount() or c1 >= self.columnCount():
            return None
        cell = self.visualRect(self.model().index(r1, c1))
        if cell.width() <= 0 or cell.height() <= 0:
            return None
        return QRect(cell.right() - 4, cell.bottom() - 4, 8, 8)

    def _near_handle(self, pos):
        hr = self._handle_rect()
        if hr is None:
            return False
        return QRect(hr.x() - 5, hr.y() - 5, hr.width() + 10,
                     hr.height() + 10).contains(pos)

    def _row_below_last(self, pos):
        """pos 落在最后一行下面时估算它对应的“虚拟行号”，否则返回 -1。

        QTableView 对超出 rowCount 的位置 indexAt() 是无效的，以前拖动填充
        柄到表格末尾下方就直接没反应；这里按行高把下面的空白区折算成行号，
        松手时由 MainWindow.apply_fill_drag 真正把行追加进模型。
        """
        if self.rowCount() <= 0 or pos.y() < 0 or self.columnAt(pos.x()) < 0:
            return -1
        last = self.rowCount() - 1
        br = self.visualRect(self.model().index(last, 0))
        if br.width() <= 0 or pos.y() <= br.bottom():
            return -1
        rh = max(1, self.rowHeight(last))
        extra = int((pos.y() - br.bottom()) / rh) + 1
        return last + extra

    def _grow_fill_rows(self, chunk=10):
        """拖动填充时表格铺满可视区：在视图末尾临时长出新行。

        只改视图的 rowCount；模型里的行在松手时由 apply_fill_drag 一次性追加。
        取消拖动时 mouseReleaseEvent 会把行数还原。
        """
        if self._fill_drag is None:
            return False
        base = getattr(self, '_fill_orig_rows', self.rowCount())
        limit = min(base + MAX_FILL_NEW_ROWS, MAX_ROWS)
        if self.rowCount() >= limit:
            return False
        self.setRowCount(min(self.rowCount() + chunk, limit))
        self.scrollToBottom()
        return True

    def _cell_rect(self, row, col):
        """单元格矩形；row 超出当前行数时按行高外推，供填充预览使用。"""
        if 0 <= row < self.rowCount() and 0 <= col < self.columnCount():
            r = self.visualRect(self.model().index(row, col))
            if r.width() > 0 and r.height() > 0:
                return r
        last = max(0, self.rowCount() - 1)
        ref = self.visualRect(self.model().index(last, col))
        if ref.width() <= 0:
            return QRect()
        rh = max(1, self.rowHeight(last))
        top = ref.bottom() + 1 + (row - last - 1) * rh
        return QRect(ref.left(), top, ref.width(), rh)

    def _extend_target(self, pos):
        """根据拖动位置算填充目标 rect（不含源区）。方向按位移大小自动判。"""
        src = self._fill_drag['src']
        r0, r1, c0, c1 = src
        idx = self.indexAt(pos)
        tr, tc = (idx.row(), idx.column()) if idx.isValid() else (-1, -1)
        if tr < 0:
            tr = self._row_below_last(pos)      # 越过末尾：虚拟行，松手后自动加行
        sp = self._fill_drag['start']
        dx, dy = pos.x() - sp.x(), pos.y() - sp.y()
        if abs(dy) >= abs(dx):
            if dy >= 0:
                # 表格铺满窗口、鼠标贴在底边时没有空白区可拖：临时长行并滚动，
                # 这样可以一直往下拖（V4.1）。
                if pos.y() >= self.viewport().height() - 16 and \
                        tr >= self.rowCount() - 1 and self._grow_fill_rows():
                    idx = self.indexAt(pos)
                    tr, tc = (idx.row(), idx.column()) if idx.isValid() else (-1, -1)
                    if tr < 0:
                        tr = self._row_below_last(pos)
                if tr <= r1:
                    return None
                base = getattr(self, '_fill_orig_rows', self.rowCount())
                tr = min(tr, r1 + MAX_FILL_NEW_ROWS,
                         base + MAX_FILL_NEW_ROWS - 1)
                return (r1 + 1, tr, c0, c1)          # 向下（可越过末尾）
            if tr >= r0:
                return None
            return (tr, r0 - 1, c0, c1)              # 向上
        else:
            if tc < 0:
                return None
            if dx >= 0:
                if tc <= c1:
                    return None
                return (r0, r1, c1 + 1, tc)          # 向右
            if tc >= c0:
                return None
            return (r0, r1, tc, c0 - 1)              # 向左

    @staticmethod
    def _union(src, tgt):
        r0 = min(src[0], tgt[0]); r1 = max(src[1], tgt[1])
        c0 = min(src[2], tgt[2]); c1 = max(src[3], tgt[3])
        return (r0, r1, c0, c1)

    def _fill_preview_rect(self):
        """填充拖动预览的虚线框（源区 + 目标区并集）。

        返回 None 表示当前没有可预览的拖动。
        单独拆出来是为了能直接断言「框的位置和大小 == 并集单元格区域」，
        早前把 adjusted 的增量算成 br.right()-tl.left()，框会宽出一整格。
        """
        if self._fill_drag is None:
            return None
        tgt = self._fill_drag.get('tgt')
        if not tgt:
            return None
        u = self._union(self._fill_drag['src'], tgt)
        tl = self._cell_rect(u[0], u[2])
        br = self._cell_rect(u[1], u[3])
        if tl.width() <= 0 or br.width() <= 0:
            return None
        # adjusted 的右/下增量是相对「边的位置」加的，必须用
        # br.right()-tl.right()、br.bottom()-tl.bottom()；
        # 早前写成 br.right()-tl.left() 会多出一个整格的宽/高，
        # 看着就像虚框拉到了旁边的单元格。
        return tl.adjusted(0, 0, br.right() - tl.right(), br.bottom() - tl.bottom())

    def _rect_region(self, rect):
        """rect → QItemSelectionModel 选择（填充/刷子预览用）。"""
        r0, r1, c0, c1 = rect
        tl = self.model().index(r0, c0)
        br = self.model().index(r1, c1)
        sel = QItemSelection(tl, br)
        self.selectionModel().select(sel, QItemSelectionModel.ClearAndSelect)

    # ---------- 事件 ----------
    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            pos = event.pos()
            if self.paint_mode:
                idx = self.indexAt(pos)
                if idx.isValid():
                    self._paint_drag = {'anchor': (idx.row(), idx.column()),
                                        'cur': (idx.row(), idx.column())}
                    event.accept()
                    return
            elif self._near_handle(pos):
                rect = self.sel_rect()
                if rect is not None:
                    self._fill_drag = {'src': rect, 'start': pos, 'tgt': None}
                    self._fill_orig_rows = self.rowCount()
                    event.accept()
                    return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        pos = event.pos()
        if self._fill_drag is not None:
            self._fill_drag['tgt'] = self._extend_target(pos)
            self.viewport().update()
            event.accept()
            return
        if self._paint_drag is not None:
            idx = self.indexAt(pos)
            if idx.isValid():
                self._paint_drag['cur'] = (idx.row(), idx.column())
                a, cur = self._paint_drag['anchor'], self._paint_drag['cur']
                self._rect_region((min(a[0], cur[0]), max(a[0], cur[0]),
                                   min(a[1], cur[1]), max(a[1], cur[1])))
            event.accept()
            return
        # 悬停光标
        if self.paint_mode or self._near_handle(pos):
            self.setCursor(Qt.CrossCursor)
        else:
            self.setCursor(Qt.ArrowCursor)
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton and self._fill_drag is not None:
            drag, self._fill_drag = self._fill_drag, None
            self.viewport().update()
            tgt = drag.get('tgt')
            orig = getattr(self, '_fill_orig_rows', None)
            if tgt is None and orig is not None:
                self.setRowCount(orig)      # 取消：撤销拖动时长出的临时行
            self._fill_orig_rows = None
            if tgt is not None and self.on_fill_apply:
                self.on_fill_apply(drag['src'], tgt)
            event.accept()
            return
        if event.button() == Qt.LeftButton and self._paint_drag is not None:
            drag, self._paint_drag = self._paint_drag, None
            a, cur = drag['anchor'], drag['cur']
            rect = (min(a[0], cur[0]), max(a[0], cur[0]),
                    min(a[1], cur[1]), max(a[1], cur[1]))
            if self.on_paint_apply:
                self.on_paint_apply(rect)
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def paintEvent(self, event):
        super().paintEvent(event)
        p = QPainter(self.viewport())
        # 填充拖动预览：源区 + 目标区整体虚线框
        rect = self._fill_preview_rect()
        if rect is not None:
            # 目标区铺一层淡蓝底色，一眼能看出「将要填到哪里」
            src = self._fill_drag['src']
            tgt = self._fill_drag.get('tgt')
            if tgt:
                tl = self._cell_rect(tgt[0], tgt[2])
                br = self._cell_rect(tgt[1], tgt[3])
                if tl.width() > 0 and br.width() > 0:
                    area = tl.adjusted(0, 0, br.right() - tl.right(),
                                       br.bottom() - tl.bottom())
                    p.fillRect(area, QBrush(QColor(47, 125, 224, 38)))
            p.setPen(QPen(QColor('#2f7de0'), 1, Qt.DashLine))
            p.drawRect(rect)
            return
        # 平时画填充柄小方块
        hr = self._handle_rect()
        if hr is not None and not self.paint_mode and not self.state() & QAbstractItemView.EditingState:
            p.setPen(QPen(QColor('#2f7de0'), 1))
            p.setBrush(QBrush(QColor('#2f7de0')))
            p.drawRect(hr)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self.on_resize is not None:
            self.on_resize()

    def keyPressEvent(self, event):
        if event.matches(QKeySequence.Paste) or (
                event.modifiers() & Qt.ControlModifier and event.key() == Qt.Key_V):
            # 所有粘贴（含单个单元格文本、本表内部复制/剪切的结构化数据）都走自定义粘贴
            if self.on_paste and not self.state() & QAbstractItemView.EditingState:
                self.on_paste(QApplication.clipboard().text())
                return
        # 末尾行敲回车：自动追加新行（WPS 同款）
        if (event.key() in (Qt.Key_Return, Qt.Key_Enter)
                and not self.state() & QAbstractItemView.EditingState):
            # V3.7.0：回车键效果 = 向右 时，光标往右走一格
            if getattr(self, 'enter_dir', 'down') == 'right':
                self._move_cursor_right()
                return
            if self.on_enter_last and self.currentRow() >= self.rowCount() - 1:
                self.on_enter_last()
                return
        if event.matches(QKeySequence.Copy) or (
                event.modifiers() & Qt.ControlModifier and event.key() == Qt.Key_C):
            if self.on_copy and not self.state() & QAbstractItemView.EditingState:
                self.on_copy()
                return
        if event.matches(QKeySequence.Cut) or (
                event.modifiers() & Qt.ControlModifier and event.key() == Qt.Key_X):
            if self.on_cut and not self.state() & QAbstractItemView.EditingState:
                self.on_cut()
                return
        if event.key() == Qt.Key_Escape:
            if self.on_escape and (self.paint_mode or self._fill_drag):
                self.on_escape()
                return
        # Insert 在下方插入行，Delete 删除选中内容（整行/整列/单元格由主窗口判断）
        if event.key() == Qt.Key_Insert:
            if self.on_insert:
                self.on_insert()
            return
        if event.key() == Qt.Key_Delete and not (event.modifiers() & Qt.ControlModifier):
            if self.on_delete:
                self.on_delete()
            return
        super().keyPressEvent(event)

    def _move_cursor_right(self):
        """回车键效果 = 向右：光标往右一格，超出则回到下一行第一格。"""
        r, c = self.currentRow(), self.currentColumn()
        if c + 1 < self.columnCount():
            self.setCurrentCell(r, c + 1)
        else:
            nr = min(r + 1, max(0, self.rowCount() - 1))
            self.setCurrentCell(nr, 0)


from PyQt5.QtGui import QKeySequence


class LiveSyncDelegate(QStyledItemDelegate):
    """单元格委托：

    * 公式列：进入编辑时把编辑器里的每一次按键实时同步到公式辅助框
      （QTableWidget 的 itemChanged 只在编辑结束后才发出，做不到"边输入边显示"）；
      同时单元格自身用与辅助框完全相同的配色绘制（数字红、符号黑、注释绿…），
      方便对照检查；
    * 单位列：给出常用工程计量单位下拉框（可编辑，允许自定义单位）；
    * 不计列：勾选框画在单元格正中间，点格内任意位置即可切换。
    """

    def __init__(self, win):
        super().__init__(win.table)
        self.win = win

    # ---------- 编辑 ----------
    def createEditor(self, parent, option, index):
        key = self.win.col_key(index.column())
        if key == 'no_count':
            return None                 # 勾选框不需要文本编辑器
        if key == 'img':
            return None                 # V3.7.5 图纸列：双击走放大/截图，不进文本编辑
        # V3.7.9：合计行的 名称/工程量/公式 由程序自动汇总，不允许手工编辑
        try:
            _r = self.win.current_section.rows[index.row()]
            if getattr(_r, 'total_row', False) and key in ('value', 'name', 'formula'):
                return None
        except (IndexError, AttributeError):
            pass
        # V3.7.3：编辑器跟随单元格对齐——序号/编号/单位/工程量等默认居中的列，
        # 双击进入输入时文字也居中显示（以前编辑器一律靠左，看着像没居中）。
        try:
            al = index.data(Qt.TextAlignmentRole)
        except Exception:
            al = None
        if key == 'unit':
            cb = QComboBox(parent)
            cb.setEditable(True)
            cb.setInsertPolicy(QComboBox.NoInsert)
            cb.addItems(UNIT_LIST)
            cb.setMaxVisibleItems(18)
            cb.view().setMinimumWidth(130)
            cb.setToolTip('选择常用单位，或直接输入自定义单位\n'
                          'm/m2/m3/kg 保留2位、t 保留3位、个/块/套/处/台/组 取整')
            if isinstance(al, int) and al and cb.lineEdit() is not None:
                cb.lineEdit().setAlignment(Qt.Alignment(al))
            # activated 在 popup 的鼠标按下处理过程中发出：若此时同步 closeEditor
            # 销毁弹窗，Qt 后续对 popup 的处理会落空，表现为“选项点不中”。
            # 延时到事件循环尾部再提交/关闭，popup 先正常收完这一次点击。
            state = {'done': False}

            def _delayed_commit(ed=cb, st=state):
                if st['done']:
                    return
                st['done'] = True
                try:
                    self._commit(ed)
                except (RuntimeError, TypeError):
                    pass    # 编辑器可能已被 QTableWidget 正常关闭销毁
                    # （销毁后的 QComboBox 再 emit commitData 会抛 TypeError）

            cb.activated[int].connect(lambda _i: QTimer.singleShot(0, _delayed_commit))
            return cb
        editor = super().createEditor(parent, option, index)
        if isinstance(editor, QLineEdit) and isinstance(al, int) and al:
            editor.setAlignment(Qt.Alignment(al))
        if isinstance(editor, QLineEdit) and self.win._col_is_formula_cell(key):
            # V3.9：计算公式列之外的列（备注 / 自定义列）同样实时同步到辅助框
            self.win._cell_editor = editor
            self.win._ref_anchor = ''
            editor.setToolTip('WPS 式引用：编辑时点击其它单元格可直接插入地址，'
                              'Shift+点击插入区间 SUM(B2:B5)')
            editor.textChanged.connect(self.win.on_cell_editor_text)
            editor.destroyed.connect(self.win._on_editor_destroyed)
        # V3.7.0：符号即时翻译 + 回车键效果（向下 / 向右）
        try:
            editor.installEventFilter(self.win.ensure_cell_filter(self))
        except Exception:
            pass
        return editor

    def _commit(self, editor):
        """下拉框选中一项后立刻写回单元格并结束编辑。"""
        self.commitData.emit(editor)
        self.closeEditor.emit(editor, QAbstractItemDelegate.NoHint)

    def setEditorData(self, editor, index):
        if isinstance(editor, QComboBox):
            editor.setCurrentText(str(index.data(Qt.EditRole) or ''))
            # 不做 selectAll：全选状态下点击弹窗选项在部分 Qt/样式组合下会失效，
            # 让行编辑保持普通光标即可，弹窗点选与手动输入都正常。
            return
        # V3.9：备注列 / 自定义列里写了公式时，格子里显示的是算出来的数值，
        # 但双击编辑要看到原公式（QTableWidgetItem 的 EditRole 始终跟随
        # DisplayRole，无法单独存原文，所以由这里从模型取）。
        try:
            key = self.win.col_key(index.column())
            if key == 'value':
                # V5.1：明细子目的工程量格可以直接写公式，
                # 双击编辑要看到原文（格子里显示的是算出来的数值）。
                rows = self.win.current_section.rows
                if 0 <= index.row() < len(rows):
                    src = cell_source_text(rows[index.row()], 'value')
                    if src:
                        editor.setText(src)
                        return
            elif key != 'formula' and self.win._col_is_formula_cell(key):
                rows = self.win.current_section.rows
                if 0 <= index.row() < len(rows):
                    src = cell_source_text(rows[index.row()], key)
                    if src:
                        editor.setText(src)
                        return
        except Exception:
            pass
        super().setEditorData(editor, index)

    def setModelData(self, editor, model, index):
        if isinstance(editor, QComboBox):
            model.setData(index, editor.currentText().strip(), Qt.EditRole)
            return
        super().setModelData(editor, model, index)

    # ---------- 绘制 ----------
    def _hilite_color(self, index):
        """当前行 / 列高亮底色：返回 (QColor, alpha) 或 None。不改选择模式，只叠加淡色底纹。"""
        win = getattr(self, 'win', None)
        if win is None:
            return None
        table = getattr(win, 'table', None)
        if table is None or not index.isValid():
            return None
        # 选中态优先，避免与系统选中蓝底冲突
        try:
            if index in table.selectionModel().selectedIndexes():
                return None
        except Exception:
            return None
        try:
            cur = table.currentIndex()
            row_hit = bool(getattr(win, '_hilite_row', False)
                           and cur.isValid() and index.row() == cur.row())
            col_hit = bool(getattr(win, '_hilite_col', False)
                           and cur.isValid() and index.column() == cur.column())
        except Exception:
            return None
        if not (row_hit or col_hit):
            return None
        if row_hit and col_hit:
            return (QColor('#2f7de0'), 75)       # 行列交叉：稍深
        return (QColor('#2f7de0'), 40)           # 当前行 / 当前列：同一颜色

    def _overlay_hilite(self, painter, option, index):
        """在单元格绘制完成后叠加半透明高亮色块（不动 QStyle 内部状态，最安全）。"""
        h = self._hilite_color(index)
        if h is None:
            return
        color, alpha = h
        painter.save()
        try:
            c = QColor(color)
            c.setAlpha(alpha)
            painter.fillRect(option.rect, c)
        finally:
            painter.restore()

    def paint(self, painter, option, index):
        key = self.win.col_key(index.column())
        if key == 'img':
            try:
                self._paint_img(painter, option, index)
            except Exception:
                log_exception('图纸格绘制')
                super().paint(painter, option, index)
            return
        if key not in ('no_count', 'formula'):
            # V3.7.5：文本里带换行符（Alt+Enter）的格，逐行绘制
            try:
                opt0 = QStyleOptionViewItem(option)
                self.initStyleOption(opt0, index)
                if '\n' in (opt0.text or ''):
                    self._paint_multiline(painter, opt0, index)
                    self._overlay_hilite(painter, opt0, index)
                    return
            except Exception:
                log_exception('多行格绘制')
            super().paint(painter, option, index)
            try:
                self._overlay_hilite(painter, option, index)
            except Exception:
                pass
            return
        try:
            opt = QStyleOptionViewItem(option)
            self.initStyleOption(opt, index)
            text = opt.text or ''
            opt.text = ''
            if key == 'formula':
                # V3.7.0：选项配置里的“加宽括号”只影响显示，不改数据
                try:
                    text = self.win.widen_brackets(text)
                except Exception:
                    pass
            if key == 'no_count':
                opt.features &= ~QStyleOptionViewItem.HasCheckIndicator
            style = opt.widget.style() if opt.widget is not None else QApplication.style()
            # 先画背景 / 选中态 / 网格（不带文字与勾选框）
            painter.save()
            style.drawControl(QStyle.CE_ItemViewItem, opt, painter, opt.widget)
            painter.restore()
            if key == 'no_count':
                self._paint_check(painter, opt, index, style)
            else:
                self._paint_formula(painter, opt, text, index)
            self._overlay_hilite(painter, opt, index)
        except Exception:
            # 槽函数里未捕获异常会让 PyQt5 直接 qFatal（表现为 exe 闪退）
            try:
                log_exception('单元格绘制')
                super().paint(painter, option, index)
            except Exception:
                pass

    def _paint_img(self, painter, option, index):
        """图纸格：画背景后居中放缩略图；无图纸画浅色占位框。"""
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        opt.text = ''
        style = opt.widget.style() if opt.widget is not None else QApplication.style()
        painter.save()
        style.drawControl(QStyle.CE_ItemViewItem, opt, painter, opt.widget)
        painter.restore()
        pix = self.win.img_thumb_for(index.row())
        r = option.rect.adjusted(3, 3, -3, -3)
        if pix is not None and not pix.isNull():
            pm = pix.scaled(r.size(), Qt.KeepAspectRatio, Qt.SmoothTransformation)
            x = r.x() + (r.width() - pm.width()) // 2
            y = r.y() + (r.height() - pm.height()) // 2
            painter.drawPixmap(x, y, pm)
        else:
            painter.setPen(QPen(QColor('#b8c6d8'), 1, Qt.DashLine))
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(r.adjusted(6, 5, -6, -5))
            painter.setPen(QPen(QColor('#9aa8b8')))
            f = painter.font()
            f.setPointSizeF(max(7, f.pointSizeF() - 1))
            painter.setFont(f)
            painter.drawText(r, Qt.AlignCenter, '＋\n图纸')
        self._overlay_hilite(painter, option, index)

    def _paint_multiline(self, painter, opt, index):
        """带换行符的文本格：背景照常，文字逐行画（对齐跟随单元格设置）。"""
        text = opt.text or ''
        opt.text = ''
        style = opt.widget.style() if opt.widget is not None else QApplication.style()
        painter.save()
        style.drawControl(QStyle.CE_ItemViewItem, opt, painter, opt.widget)
        painter.restore()
        lines = text.split('\n')
        fm = QFontMetrics(opt.font)
        line_h = fm.height()
        total = len(lines) * line_h
        r = opt.rect.adjusted(4, 2, -4, -2)
        if opt.state & QStyle.State_Selected:
            painter.setPen(QPen(opt.palette.color(QPalette.HighlightedText)))
        else:
            painter.setPen(QPen(opt.palette.color(QPalette.Text)))
        painter.setFont(opt.font)
        al = opt.textAlignment
        halign = Qt.AlignHCenter if al & Qt.AlignHCenter else (
            Qt.AlignRight if al & Qt.AlignRight else Qt.AlignLeft)
        if al & Qt.AlignVCenter:
            y = r.top() + max(0, (r.height() - total) // 2)
        else:
            y = r.top()
        for ln in lines:
            painter.drawText(QRect(r.left(), y, r.width(), line_h),
                             halign | Qt.AlignVCenter, ln)
            y += line_h

    def sizeHint(self, option, index):
        """公式列按当前列宽折行后的真实高度，resizeRowsToContents() 用它撑高行；
        V3.7.5：带换行符的文本格、图纸格也要撑高行。"""
        key = self.win.col_key(index.column())
        if key != 'formula':
            base = super().sizeHint(option, index)
            try:
                if key == 'img':
                    if self.win.img_thumb_for(index.row()) is not None:
                        base.setHeight(int(max(base.height(), 64)))
                    return base
                opt = QStyleOptionViewItem(option)
                self.initStyleOption(opt, index)
                text = opt.text or ''
                if '\n' in text:
                    fm = QFontMetrics(opt.font)
                    need = len(text.split('\n')) * fm.height() + 10
                    base.setHeight(int(max(base.height(), min(300, need))))
            except Exception:
                log_exception('行高计算')
            return base
        base = super().sizeHint(option, index)
        try:
            opt = QStyleOptionViewItem(option)
            self.initStyleOption(opt, index)
            font = QFont(self.win.table.font())
            try:
                disp = self.win.widen_brackets(opt.text or '')
            except Exception:
                disp = opt.text or ''
            lines = self._wrap_formula(disp, max(40, option.rect.width() - 9), font)
            need = len(lines) * QFontMetrics(font).height() + 8
            base.setHeight(int(max(30, min(300, need))))
        except Exception:
            log_exception('公式行高计算')
        return base

    # ---------- 公式折行排版（颜色分词 + 自动换行） ----------
    @staticmethod
    def _char_kinds(text):
        """逐字颜色类别。compute_runs 会跳过空格/字母等无类别字符，这里补齐为 None。"""
        kinds = [None] * len(text)
        for start, length, kind in compute_runs(text):
            for i in range(start, min(len(text), start + length)):
                kinds[i] = kind
        return kinds

    @staticmethod
    def _formula_tokens(text):
        """切成 (片段, 颜色类别)：中文/符号可逐字断行，ASCII 单词尽量不断开。"""
        kinds = LiveSyncDelegate._char_kinds(text)
        tokens = []
        buf, cur = '', None

        def flush():
            nonlocal buf, cur
            if buf:
                tokens.append((buf, cur))
                buf, cur = '', None

        for ch, kind in zip(text, kinds):
            if ch == '\n':
                flush()
                tokens.append(('\n', kind))
                continue
            word_char = ch.isascii() and (ch.isalnum() or ch in '._')
            if word_char and (not buf or cur == kind):
                buf += ch
                cur = kind
            else:
                flush()
                if word_char:
                    buf, cur = ch, kind
                else:
                    tokens.append((ch, kind))
        flush()
        return tokens

    def _wrap_formula(self, text, max_width, base_font):
        """按当前列宽折成多行：[[(片段, 颜色类别), ...], ...]。"""
        fonts, fms = {}, {}

        def fms_for(kind):
            bold = kind in ('op', 'bracket', 'super')
            if bold not in fonts:
                f = QFont(base_font)
                f.setBold(bold)
                fonts[bold] = f
                fms[bold] = QFontMetrics(f)
            return fonts[bold], fms[bold]

        lines, used = [[]], 0.0
        for tok, kind in self._formula_tokens(text or ''):
            if tok == '\n':
                lines.append([])
                used = 0.0
                continue
            _f, fm = fms_for(kind)
            w = float(fm.horizontalAdvance(tok))
            if used + w > max_width and lines[-1]:
                lines.append([])
                used = 0.0
            if w > max_width and len(tok) > 1:
                for ch in tok:
                    cw = float(fm.horizontalAdvance(ch))
                    if used + cw > max_width and lines[-1]:
                        lines.append([])
                        used = 0.0
                    lines[-1].append((ch, kind))
                    used += cw
            else:
                lines[-1].append((tok, kind))
                used += w
        return lines

    def _paint_check(self, painter, opt, index, style):
        """把勾选框画在单元格正中央。"""
        state = index.data(Qt.CheckStateRole)
        cb = QStyleOptionButton()
        cb.state = QStyle.State_Enabled
        cb.state |= QStyle.State_On if state == Qt.Checked else QStyle.State_Off
        if opt.state & QStyle.State_MouseOver:
            cb.state |= QStyle.State_MouseOver
        size = style.pixelMetric(QStyle.PM_IndicatorWidth, None, opt.widget)
        cb.rect = QRect(0, 0, size, size)
        cb.rect.moveCenter(opt.rect.center())
        painter.save()
        style.drawPrimitive(QStyle.PE_IndicatorCheckBox, cb, painter, opt.widget)
        painter.restore()

    def _paint_formula(self, painter, opt, text, index):
        """按当前单元格宽高自动折行绘制，配色与公式辅助框完全一致。"""
        if not text:
            return
        base = QFont(self.win.table.font())
        fm0 = QFontMetrics(base)
        rect = opt.rect.adjusted(5, 1, -3, -1)
        if rect.width() <= 4 or rect.height() <= 4:
            return
        # 有错误时整行公式标红（与原来 setForeground 的行为一致）
        fg = index.data(Qt.ForegroundRole)
        err_color = None
        if isinstance(fg, QBrush) and fg.color().name().lower() == '#c00000':
            err_color = fg.color()
        lines = self._wrap_formula(text, rect.width(), base)
        line_h = fm0.height()
        total = len(lines) * line_h
        # 行高够就垂直居中；不够则从顶部显示（超出的由 clip 裁掉）
        y = rect.top() + (max(0, rect.height() - total) // 2) + fm0.ascent()
        painter.save()
        painter.setClipRect(rect)
        fonts = {}
        for line in lines:
            x = float(rect.left())
            for seg, kind in line:
                bold = kind in ('op', 'bracket', 'super')
                f = fonts.get(bold)
                if f is None:
                    f = QFont(base)
                    f.setBold(bold)
                    fonts[bold] = f
                painter.setFont(f)
                painter.setPen(err_color if err_color is not None
                               else QColor(FCOLOR.get(kind, '#000000')))
                w = QFontMetrics(f).horizontalAdvance(seg)
                if x + w > rect.right() + 1:
                    break
                painter.drawText(int(x), int(y), seg)
                x += w
            y += line_h
        painter.restore()

    def editorEvent(self, event, model, option, index):
        # 不计列：点格内任意处切换勾选；空格键也能切换
        if self.win.col_key(index.column()) == 'no_count':
            if event.type() == QEvent.MouseButtonRelease and event.button() == Qt.LeftButton:
                if option.rect.contains(event.pos()):
                    cur = index.data(Qt.CheckStateRole)
                    model.setData(index, Qt.Unchecked if cur == Qt.Checked else Qt.Checked,
                                  Qt.CheckStateRole)
                    return True
            if event.type() == QEvent.KeyPress and event.key() == Qt.Key_Space:
                cur = index.data(Qt.CheckStateRole)
                model.setData(index, Qt.Unchecked if cur == Qt.Checked else Qt.Checked,
                              Qt.CheckStateRole)
                return True
        return super().editorEvent(event, model, option, index)


class FitHeader(QHeaderView):
    """表头：用户手动拖动列宽时通知主窗口关闭“自动列宽”，避免又被自动排版抢回去。"""

    def __init__(self, orientation, parent=None):
        super().__init__(orientation, parent)
        self.on_manual_resize = None

    def mousePressEvent(self, event):
        if self.on_manual_resize and event.button() == Qt.LeftButton:
            try:
                if self.cursor().shape() == Qt.SplitHCursor:
                    self.on_manual_resize()
            except Exception:
                pass
        super().mousePressEvent(event)


class QuickScroll(QScrollArea):
    """快捷链接行的横向滚动容器。

    作用：链接再多也不会撑大工作区的最小宽度（否则左右面板会被挤到最窄）。
    高度按内容自适应，并在出现横向滚动条时自动让出滚动条的空间，避免文字被裁。
    """

    def __init__(self, widget, parent=None):
        super().__init__(parent)
        self.setFrameShape(QFrame.NoFrame)
        self.setWidgetResizable(True)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setMinimumWidth(180)
        self.setStyleSheet('QScrollArea { background:#eef2f7; border:none; }'
                           ' QScrollBar:horizontal { height:8px; margin:0; background:transparent; }'
                           ' QScrollBar::handle:horizontal { background:#b9c6d4; border-radius:4px; min-width:24px; }'
                           ' QScrollBar::handle:horizontal:hover { background:#8fa7bd; }'
                           ' QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { width:0; }'
                           ' QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal { background:transparent; }')
        self._content = widget
        self.setWidget(widget)

    def _fit_height(self):
        try:
            h = self._content.sizeHint().height()
        except Exception:
            h = 24
        try:
            bar = self.horizontalScrollBar()
            if bar is not None and bar.isVisible():
                h += bar.sizeHint().height()
            h = max(24, int(h))
            if self.height() != h:
                self.setFixedHeight(h)
        except Exception:
            pass

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._fit_height()

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, self._fit_height)


class ConstGrid(QTableWidget):
    """常量框：三列（常量代码 | 值 | 说明），双击就地改，可自由增删。

    框上方是“新建常量 / 删除 / 导出常量”；
    V2.4 起不再内置任何常量（钢筋单重只作模板），全部由使用者自己定义。
    """

    changed = pyqtSignal()          # 用户改动了常量（代码 / 值 / 说明）

    COLS = ['常量代码', '值', '说明']

    def __init__(self, on_batch_edit=None, parent=None):
        super().__init__(0, 3, parent)
        self._on_batch = on_batch_edit
        self._loading = False
        self.setEditTriggers(QAbstractItemView.DoubleClicked |
                             QAbstractItemView.SelectedClicked |
                             QAbstractItemView.EditKeyPressed |
                             QAbstractItemView.AnyKeyPressed)
        self.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.setSelectionMode(QAbstractItemView.SingleSelection)
        self.setFocusPolicy(Qt.StrongFocus)
        self.setShowGrid(True)
        self.setWordWrap(False)
        self.setAlternatingRowColors(False)
        self.setFrameShape(QFrame.NoFrame)
        self.verticalHeader().setVisible(False)
        # 行高下限 24（取值见 fit_rows）：行间距够大，点按钮新增/编辑都舒服
        self.verticalHeader().setMinimumSectionSize(22)
        self.verticalHeader().setDefaultSectionSize(26)
        self.setHorizontalHeaderLabels(self.COLS)
        hh = self.horizontalHeader()
        hh.setVisible(True)
        hh.setFixedHeight(21)
        hh.setSectionResizeMode(0, QHeaderView.Interactive)
        hh.setSectionResizeMode(1, QHeaderView.Interactive)
        hh.setSectionResizeMode(2, QHeaderView.Stretch)
        hh.setMinimumSectionSize(36)
        self.setColumnWidth(0, 92)
        self.setColumnWidth(1, 56)
        self.setStyleSheet('QTableWidget { background:#fbfcfe; border:1px solid #dfe3e8; '
                           'gridline-color:#e6eaef; }'
                           'QTableWidget::item { padding:0 2px; }'
                           'QTableWidget::item:selected { background:#dce9f7; color:#222; }'
                           'QHeaderView::section { background:#f0e6c8; color:#4a4020; '
                           'font-weight:400; padding:1px 2px; border:none; '
                           'border-right:1px solid #e0d6b6; border-bottom:1px solid #d8cfae; }')
        f = QFont('微软雅黑')
        f.setPointSizeF(9)
        self.setFont(f)
        self._fitting = False
        self.itemChanged.connect(self._item_changed)

    # ---------- 数据 ----------
    def set_constants(self, consts, notes=None):
        """把常量显示到网格（代码列带 @ 前缀，说明来自 notes）。"""
        notes = notes or {}
        self._loading = True
        try:
            self.clearSpans()
            self.clearContents()
            items = list((consts or {}).items())
            if not items:
                self.setRowCount(1)
                it = QTableWidgetItem('（无常量：双击或点“新建常量”）')
                it.setFlags(Qt.ItemIsEnabled)
                it.setForeground(QColor('#9aa4ae'))
                self.setItem(0, 0, it)
                self.setSpan(0, 0, 1, 3)
            else:
                self.setRowCount(len(items))
                for r, (k, v) in enumerate(items):
                    self._fill_row(r, k, fmt_const(v), notes.get(k, ''))
        finally:
            self._loading = False
        self.fit_rows()

    def _fill_row(self, r, name, value, note=''):
        it_n = QTableWidgetItem(str(name))
        it_n.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable)
        it_n.setForeground(QColor('#24507a'))
        it_n.setToolTip('常量代码（公式里写 @代码 即可参与计算）')
        it_v = QTableWidgetItem(str(value))
        it_v.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable)
        it_v.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
        it_v.setToolTip('常量数值（只能是数字）')
        it_t = QTableWidgetItem(str(note or ''))
        it_t.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable)
        it_t.setForeground(QColor('#666666'))
        it_t.setToolTip(str(note or '') or '说明（只作备注，不参与计算）')
        self.setItem(r, 0, it_n)
        self.setItem(r, 1, it_v)
        self.setItem(r, 2, it_t)

    def rows(self):
        """读出全部行：[(代码, 数值文本, 说明), ...]，保持界面顺序。"""
        out = []
        for r in range(self.rowCount()):
            n = self.item(r, 0)
            if n is None:
                continue
            name = (n.text() or '').strip()
            if not name or name.startswith('（'):
                continue
            if not name.startswith('@'):
                name = '@' + name
            v = self.item(r, 1)
            txt = ((v.text() if v else '') or '').strip()
            note = (self.item(r, 2).text() if self.item(r, 2) else '') or ''
            out.append((name, txt, note.strip()))
        return out

    def constants(self):
        """读出 {代码: 数值}（非法数值跳过并在单元格标红）。"""
        out = {}
        for r in range(self.rowCount()):
            n = self.item(r, 0)
            v = self.item(r, 1)
            if n is None or v is None:
                continue
            name = (n.text() or '').strip()
            if not name or name.startswith('（'):
                continue
            if not name.startswith('@'):
                name = '@' + name
            txt = (v.text() or '').strip()
            try:
                out[name] = float(txt)
            except (TypeError, ValueError):
                if txt:
                    v.setForeground(QColor('#c00000'))
                    v.setToolTip('“%s”不是数字，该常量暂不生效' % txt)
        return out

    def notes(self):
        """读出 {代码: 说明}。"""
        out = {}
        for name, _txt, note in self.rows():
            if note:
                out[name] = note
        return out

    def add_row(self, name='@', value=''):
        """在末尾加一行并直接进入代码编辑。"""
        if self.rowCount() == 1 and self.item(0, 0) is not None \
                and self.item(0, 0).text().startswith('（'):
            self.clearSpans()
            self.setRowCount(0)
        self._loading = True
        r = self.rowCount()
        self.setRowCount(r + 1)
        self._fill_row(r, name, value)
        self._loading = False
        self.fit_rows()
        self.setCurrentCell(r, 0)
        if self.item(r, 0) is not None:
            self.scrollToItem(self.item(r, 0), QAbstractItemView.PositionAtCenter)
        self.editItem(self.item(r, 0))
        return r

    def remove_current_row(self):
        r = self.currentRow()
        if r < 0:
            return False
        self._loading = True
        self.removeRow(r)
        self._loading = False
        self.fit_rows()
        self.changed.emit()
        return True

    # ---------- 交互 ----------
    def _item_changed(self, item):
        if self._loading:
            return
        col, text = item.column(), (item.text() or '').strip()
        if col == 0:
            # 代码：自动补 @ 前缀
            if text and not text.startswith('@') and not text.startswith('（'):
                self._loading = True
                item.setText('@' + text)
                self._loading = False
            item.setToolTip('常量代码（公式里写 @代码 即可参与计算）')
        elif col == 1:
            try:
                float(text)
                item.setForeground(QColor('#000000'))
                item.setToolTip('常量数值（只能是数字）')
            except (TypeError, ValueError):
                item.setForeground(QColor('#c00000'))
                item.setToolTip('只能填数字')
        self.changed.emit()

    def mouseDoubleClickEvent(self, event):
        idx = self.indexAt(event.pos())
        if idx.isValid():
            super().mouseDoubleClickEvent(event)
            return
        # 双击空白区域 → 批量编辑
        if self._on_batch is not None:
            self._on_batch()

    def contextMenuEvent(self, event):
        idx = self.indexAt(event.pos())
        m = QMenu(self)
        m.addAction('新建常量', lambda: self.add_row())
        if idx.isValid():
            self.setCurrentCell(idx.row(), idx.column())
            m.addAction('编辑本行', lambda: self.editItem(self.item(idx.row(), idx.column())))
            m.addAction('删除本行', self.remove_current_row)
        m.addSeparator()
        m.addAction('批量编辑 / 粘贴…', lambda: self._on_batch() if self._on_batch else None)
        m.exec_(event.globalPos())

    # ---------- 布局 ----------
    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.fit_rows()

    def fit_rows(self):
        """按框体尺寸分配行高（框体可拖动改变大小时不必重新排版）。

        行高下限 24px：以前为了“不出现滚动条”把行压到 15px，
        输入时常量行挤在一起很难点，V2.5 起宁可出竖向滚动条也保证每行够高。
        """
        rows = self.rowCount()
        if self._fitting:
            return
        self._fitting = True
        try:
            # 列宽：代码 45%、值 22%，其余给说明（窗口窄时也保证“值”不被截断）
            avail = self.viewport().width()
            if avail > 80:
                w0 = max(64, min(150, int(avail * 0.45)))
                w1 = max(48, min(90, int(avail * 0.22)))
                if self.columnWidth(0) != w0:
                    self.setColumnWidth(0, w0)
                if self.columnWidth(1) != w1:
                    self.setColumnWidth(1, w1)
            if rows <= 0:
                return
            h = self.viewport().height()
            row_h = max(24, min(34, (h - 2) // rows)) if h > 0 else 26
            for r in range(rows):
                if self.rowHeight(r) != row_h:
                    self.setRowHeight(r, row_h)
        finally:
            self._fitting = False


class FoldStrip(QFrame):
    """两块面板之间的窄条（充当分割条），条上放两个小箭头按钮：

    一个收起相邻面板，一个展开——点一下工作区就变大 / 复原。
    """

    def __init__(self, vertical=True, fold_text='◀', open_text='▶',
                 fold_tip='收起面板', open_tip='展开面板', parent=None):
        super().__init__(parent)
        self.vertical = vertical
        self.setObjectName('foldStrip')
        if vertical:
            self.setFixedWidth(20)
            lay = QVBoxLayout(self)
            self.setCursor(Qt.ArrowCursor)
        else:
            self.setFixedHeight(19)
            lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 2, 0, 2)
        lay.setSpacing(1)
        lay.addStretch(1)
        self.btn_fold = self._mk(fold_text, fold_tip)
        self.btn_open = self._mk(open_text, open_tip)
        lay.addWidget(self.btn_fold)
        lay.addWidget(self.btn_open)
        lay.addStretch(1)
        self.setStyleSheet('#foldStrip { background:#eef2f7; border:none; '
                           'border-left:1px solid #e0e6ee; }')
        self.set_folded(False)

    def _mk(self, text, tip):
        b = QToolButton(self)
        b.setText(text)
        b.setToolTip(tip)
        b.setCursor(Qt.PointingHandCursor)
        b.setAutoRaise(True)
        if self.vertical:
            b.setFixedSize(19, 24)
        else:
            b.setFixedSize(28, 16)
        b.setStyleSheet(
            'QToolButton { border:1px solid #c9d6e3; border-radius:2px; background:#ffffff;'
            ' color:#3c6b9c; font-size:9pt; padding:0; }'
            ' QToolButton:hover { background:#dceafa; border-color:#8fb3d6; }'
            ' QToolButton:pressed { background:#c9dcf2; }'
            ' QToolButton:disabled { background:#f2f5f8; border-color:#e3e9f0; color:#c2cbd5; }')
        return b

    def set_folded(self, folded):
        """收起状态：只亮“展开”按钮，避免误点。"""
        self.btn_fold.setEnabled(not folded)
        self.btn_open.setEnabled(bool(folded))


class NavStrip(QFrame):
    """工作区左缘的常驻窄条：左侧导航栏的显示 / 收起开关。

    V4.4：原来唯一的“展开导航”按钮放在公式辅助栏顶部的快捷链接行里，
    而单位工程汇总视图（以及任何隐藏公式辅助栏的场合）会把整条公式栏隐藏，
    导航一旦收起就没法再打开——用户表现为“窗口最大化后找不到导航栏”。
    这里把开关固定在工作区左缘：任何视图、任何窗口大小都在同一个位置。
    """

    def __init__(self, on_toggle, parent=None):
        super().__init__(parent)
        self.setObjectName('navStrip')
        self.setFixedWidth(19)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 2, 0, 0)
        lay.setSpacing(2)
        self.btn = QToolButton(self)
        self.btn.setFixedSize(17, 24)
        self.btn.setCursor(Qt.PointingHandCursor)
        self.btn.setAutoRaise(True)
        self.btn.setStyleSheet(
            'QToolButton { border:1px solid #c9d6e3; border-radius:2px; background:#ffffff;'
            ' color:#3c6b9c; font-size:9pt; padding:0; }'
            ' QToolButton:hover { background:#dceafa; border-color:#8fb3d6; }'
            ' QToolButton:pressed { background:#c9dcf2; }')
        self.btn.clicked.connect(lambda checked=False: on_toggle())
        lay.addWidget(self.btn)
        lay.addStretch(1)
        self.setStyleSheet('#navStrip { background:#f7f9fb; border-right:1px solid #e0e6ee; }')
        self.set_state(False)

    def set_state(self, folded):
        """folded=True 表示导航已收起，按钮变成“展开”。"""
        self.btn.setText('▶' if folded else '◀')
        self.btn.setToolTip('展开左侧导航栏（项目结构）' if folded
                            else '收起左侧导航栏（工作区变宽）')


def natural_key(text):
    """编号排序用的自然序（2 排在 10 前面）。"""
    return [int(t) if t.isdigit() else t for t in re.split(r'(\d+)', str(text or ''))]


def sort_text_key(text):
    """文本 → 可安全比较的排序键（数字段按数值、其余按文字，类型统一）。

    natural_key 返回的是 [str, int, str] 这种混合列表，两个这样的列表直接比
    会报 TypeError（int 和 str 不能比）——汇总表要同时比多个字段，所以这里
    把每一段统一转成 (类型标记, 数值, 文本) 三元组。
    """
    out = []
    for p in natural_key(str(text or '')):
        if isinstance(p, int):
            out.append((0, p, ''))
        else:
            out.append((1, 0, str(p)))
    return tuple(out)


def summary_sort_key(fields, keys, sec_index, value):
    """汇总表的排序键（分类汇总 / 单位工程汇总共用）。

    V5.0：分组字段里只要带了「分部」，就以分部为首要排序键——分部按它在树里
    的先后排列（1罐基 → 2火车卸车泵棚 → 3防火堤隔堤），同一分部的组连成一整块，
    块内再按其余字段自然序、最后按合计降序。
    以前一律按合计降序排，同一分部被拆得到处都是（用户体感：分部的汇总量是乱的）。
    没有「分部」维度时维持原样：按字段自然序、合计降序。
    """
    idxs = list(range(len(fields)))
    head = 0
    if 'section' in fields:
        i = fields.index('section')
        name = keys[i] if i < len(keys) else ''
        head = sec_index.get(name, len(sec_index) + 1)
        idxs.remove(i)
    parts = [head]
    for j in idxs:
        parts.append(sort_text_key(keys[j] if j < len(keys) else ''))
    parts.append(-float(value or 0))
    return tuple(parts)


def match_filters(text_of, filters, match_all=True):
    """按筛选条件判断某一行是否参与汇总（分类汇总 / 单位工程汇总共用）。

    text_of(field) -> 该行在指定字段上的显示值；
    filters 为 (字段, 关系, 值) 列表，关系见 MultiSummaryDialog.OPS；
    多条条件按 match_all 决定「全部满足(AND)」还是「任一满足(OR)」。
    """
    if not filters:
        return True
    results = []
    for field, op, value in filters:
        text = text_of(field)
        val = (value or '').strip()
        if op == 'contains':
            ok = bool(val) and val in text
        elif op == 'not_contains':
            ok = not val or val not in text
        elif op == 'eq':
            ok = text == val
        elif op == 'ne':
            ok = text != val
        elif op == 'empty':
            ok = (not text) or text.startswith('（无')
        else:                       # not_empty
            ok = bool(text) and not text.startswith('（无')
        results.append(ok)
    return all(results) if match_all else any(results)


class SummaryPanel(QFrame):
    """右侧分类汇总面板。

    可按 编号 / 项目名称 / 部位 / 分部 / 单位 把计算数据分类合计，
    结果可直接导出 Excel 或复制到剪贴板。
    """

    MODES = [('code', '按编号'), ('name', '按项目名称'), ('part', '按部位'),
             ('section', '按分部'), ('unit', '按单位')]
    MODE_COL = {'code': '编号', 'name': '项目名称', 'part': '部位',
                'section': '分部', 'unit': '单位'}

    def __init__(self, win, parent=None):
        super().__init__(parent)
        self.win = win
        self.setObjectName('summaryPanel')
        self.setMinimumWidth(230)
        self.setStyleSheet('#summaryPanel { background:#fdfcf8; border-left:1px solid #dfe3e8; }'
                           '#summaryPanel QTableWidget { background:#ffffff; }')
        self._groups = []
        self._total = (0.0, 0)
        self._units = set()
        # 汇总表列宽按表头文字记住，刷新 / 重开后仍保持用户拖出来的宽度
        self._col_widths = dict(win.settings.value('summary_col_widths', {}, type=dict) or {})

        v = QVBoxLayout(self)
        v.setContentsMargins(5, 4, 5, 4)
        v.setSpacing(4)

        head = QHBoxLayout()
        head.setSpacing(4)
        lb = QLabel('分类汇总')
        lb.setStyleSheet('font-weight:600; color:#4a4020;')
        head.addWidget(lb)
        head.addStretch(1)
        self.lbl_info = QLabel('')
        self.lbl_info.setStyleSheet('color:#8a8a8a; font-size:9pt;')
        head.addWidget(self.lbl_info)
        # 分隔改成 1px 细线后，收起按钮挪到面板标题行
        self.btn_fold = QToolButton(self)
        self.btn_fold.setText('▶')
        self.btn_fold.setToolTip('收起分类汇总面板（工作区变宽）')
        self.btn_fold.setCursor(Qt.PointingHandCursor)
        self.btn_fold.setAutoRaise(True)
        self.btn_fold.setFixedSize(26, 26)
        self.btn_fold.setStyleSheet('QToolButton { border:1px solid #d5dbe2; border-radius:2px; '
                                    'background:#fff; color:#3c6b9c; font-size:12pt; padding:0; }'
                                    'QToolButton:hover { background:#e8f0fa; border-color:#9dbce0; }')
        self.btn_fold.clicked.connect(lambda: self.win.fold_summary(True))
        head.addWidget(self.btn_fold)
        # 放大汇总：隐藏主工作区，让汇总表占满窗口；再点还原
        self.btn_max = QToolButton(self)
        self.btn_max.setText('⤢')
        self.btn_max.setToolTip('放大分类汇总（隐藏主工作区）')
        self.btn_max.setCursor(Qt.PointingHandCursor)
        self.btn_max.setAutoRaise(True)
        self.btn_max.setFixedSize(26, 26)
        self.btn_max.setStyleSheet(self.btn_fold.styleSheet())
        self.btn_max.clicked.connect(lambda: self.win.toggle_summary_max())
        head.addWidget(self.btn_max)
        v.addLayout(head)

        mode_row = QHBoxLayout()
        mode_row.setSpacing(4)
        self.mode = QComboBox()
        for key, label in self.MODES:
            self.mode.addItem(label, key)
        self.mode.setToolTip('按哪个字段把计算数据分类汇总（单条件模式）')
        mode_row.addWidget(self.mode, 1)
        self.btn_multi = QPushButton('多条件…')
        self.btn_multi.setToolTip('多字段分组 + 多条筛选条件')
        self.btn_multi.setStyleSheet('QPushButton { padding:3px 6px; font-size:9pt; }')
        self.btn_multi.clicked.connect(self.open_multi_dialog)
        mode_row.addWidget(self.btn_multi)
        self.btn_clear_multi = QPushButton('单条件')
        self.btn_clear_multi.setToolTip('清除多条件，恢复按上方方式汇总')
        self.btn_clear_multi.setStyleSheet('QPushButton { padding:3px 6px; font-size:9pt; }')
        self.btn_clear_multi.setVisible(False)
        # clicked 会带 checked(bool) 参数，直接连会把它当 refresh 传进去（点了不刷新）
        self.btn_clear_multi.clicked.connect(lambda _c=False: self.clear_multi())
        mode_row.addWidget(self.btn_clear_multi)
        v.addLayout(mode_row)
        self.multi = None                 # None=单条件；dict=多字段/多筛选

        self.only_cur = QCheckBox('仅当前分部（含下级）')
        self.only_cur.setToolTip('勾选后只汇总左侧选中的分部；不勾选汇总全部计算书')
        v.addWidget(self.only_cur)
        # V4.1：单位工程汇总下一级——只取当前单位工程的直接下级表，
        # 更深层的明细表自动排除；分组列仍按上方"按XX"的选择。
        self.only_next = QCheckBox('仅当前单位工程的下一级（排除明细表）')
        self.only_next.setToolTip('选中单位工程（或其下级表）时，只汇总它的直接下级计算书；'
                                  '更深层的明细表不参与，分组按上方设定的列名')
        v.addWidget(self.only_next)

        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(['分类', '单位', '合计', '行数'])
        self.table.verticalHeader().setVisible(False)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        # 与工作区表格一致：可多选单元格、可复制、可调列宽行高
        self.table.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        # 表格的最小宽度：不设的话 QTableWidget 会把“所有列宽之和”当最小宽度，
        # 从而把左右面板挤到最窄（列宽本来就是自适应的，滚动条即可）
        self.table.setMinimumWidth(240)
        self.table.setAlternatingRowColors(True)
        self.table.setWordWrap(False)
        self.table.setStyleSheet('QTableWidget::item { padding:2px 3px; }')
        hh = self.table.horizontalHeader()
        # 所有列都允许拖动宽度（原来第 0 列是 Stretch，项目名称列拖不动）
        for i, w in ((0, 160), (1, 42), (2, 84), (3, 40)):
            hh.setSectionResizeMode(i, QHeaderView.Interactive)
            title = self.table.horizontalHeaderItem(i).text()
            self.table.setColumnWidth(i, int(self._col_widths.get(title, w)))
        hh.sectionResized.connect(self._on_col_resized)
        self.table.verticalHeader().setDefaultSectionSize(24)
        self._setup_table_ops()
        v.addWidget(self.table, 1)

        bar = QHBoxLayout()
        bar.setSpacing(4)
        b_ref = QPushButton('刷新')
        b_ref.clicked.connect(self.refresh)
        b_exp = QPushButton('导出')
        b_exp.setToolTip('把当前汇总结果导出为 Excel 表格')
        b_exp.clicked.connect(self.export_excel)
        b_cp = QPushButton('复制')
        b_cp.setToolTip('复制汇总表（可直接粘贴到 WPS / Excel）')
        b_cp.clicked.connect(self.copy_to_clipboard)
        self.btn_export, self.btn_copy = b_exp, b_cp
        for b in (b_ref, b_exp, b_cp):
            b.setStyleSheet('QPushButton { padding:3px 6px; font-size:9pt; }')
            bar.addWidget(b)
        v.addLayout(bar)

        self.mode.currentIndexChanged.connect(lambda _i: self.clear_multi())
        self.only_cur.stateChanged.connect(lambda _s: self._scope_changed('cur'))
        self.only_next.stateChanged.connect(lambda _s: self._scope_changed('next'))

    # ---------------- 汇总表的行列操作（与工作区表格一致） ----------------
    def _setup_table_ops(self):
        t = self.table
        t.setContextMenuPolicy(Qt.CustomContextMenu)
        t.customContextMenuRequested.connect(self.table_menu)
        hh = t.horizontalHeader()
        hh.setContextMenuPolicy(Qt.CustomContextMenu)
        hh.customContextMenuRequested.connect(self.header_menu)
        # 双击列分隔线：该列列宽自适应当前内容
        hh.sectionHandleDoubleClicked.connect(lambda i: self.fit_columns([i]))
        corner = t.findChild(QAbstractButton)
        if corner is not None:
            corner.setToolTip('点击全选；右键可设置列宽 / 行高自适应、复制')
            corner.setContextMenuPolicy(Qt.CustomContextMenu)
            corner.customContextMenuRequested.connect(
                lambda p, w=corner: self.corner_menu(w.mapToGlobal(p)))
        # Ctrl+C 复制选中的单元格（与工作区一致）
        sc = QShortcut(QKeySequence.Copy, t)
        sc.setContext(Qt.WidgetShortcut)
        sc.activated.connect(self.copy_selection)

    def copy_selection(self):
        """复制选中区域为 TSV（可直接粘到 WPS/Excel）。"""
        idxs = self.table.selectedIndexes()
        if not idxs:
            self.win.status.showMessage('请先选中要复制的汇总单元格', 2500)
            return
        rows = sorted({i.row() for i in idxs})
        cols = sorted({i.column() for i in idxs})
        lines = []
        for r in rows:
            vals = []
            for c in cols:
                it = self.table.item(r, c)
                vals.append(it.text() if it is not None else '')
            lines.append('\t'.join(vals))
        QApplication.clipboard().setText('\n'.join(lines))
        self.win.status.showMessage('已复制汇总表 %d 行 × %d 列' % (len(rows), len(cols)), 2500)

    def _on_col_resized(self, col, old, new):
        """用户拖动列分隔线后记住宽度，按表头文字存，刷新后仍生效。"""
        hi = self.table.horizontalHeaderItem(col)
        if hi is None or new <= 0:
            return
        self._col_widths[hi.text()] = int(new)
        try:
            self.win.settings.setValue('summary_col_widths', self._col_widths)
        except Exception:
            pass

    def fit_columns(self, cols=None):
        """按内容自动列宽（与工作区“列宽自适应”同样的口径）。"""
        hh = self.table.horizontalHeader()
        fm = QFontMetrics(self.table.font())
        measure = getattr(fm, 'horizontalAdvance', None) or fm.width
        cols = list(range(self.table.columnCount())) if cols is None else list(cols)
        for c in cols:
            if not (0 <= c < self.table.columnCount()):
                continue
            w = measure(self.table.horizontalHeaderItem(c).text() if
                        self.table.horizontalHeaderItem(c) else '') + 26
            for r in range(self.table.rowCount()):
                it = self.table.item(r, c)
                if it is not None and it.text():
                    w = max(w, measure(it.text()) + 22)
            if c == 0:
                w = max(80, min(240, w))
            else:
                w = max(40, min(140, w))
            hh.setSectionResizeMode(c, QHeaderView.Interactive)
            self.table.setColumnWidth(c, w)

    def fit_rows(self):
        """行高自适应：按内容撑高，最小 22。"""
        self.table.resizeRowsToContents()
        for r in range(self.table.rowCount()):
            self.table.setRowHeight(r, max(22, min(80, self.table.rowHeight(r))))

    def set_col_width_dialog(self, col):
        """输入像素值设置汇总表某一列列宽。"""
        hi = self.table.horizontalHeaderItem(col)
        title = hi.text() if hi is not None else '本列'
        val, ok = QInputDialog.getInt(self, '设置列宽',
                                      '「%s」列宽（像素，30–600）：' % title,
                                      self.table.columnWidth(col), 30, 600, 1)
        if ok:
            self.table.setColumnWidth(col, val)

    def set_row_height_dialog(self, row):
        """输入像素值设置汇总表某一行行高。"""
        val, ok = QInputDialog.getInt(self, '设置行高',
                                      '行高（像素，18–120）：',
                                      self.table.rowHeight(row), 18, 120, 1)
        if ok:
            self.table.setRowHeight(row, val)

    def reset_rows(self):
        for r in range(self.table.rowCount()):
            self.table.setRowHeight(r, 24)

    def header_menu(self, pos):
        h = self.table.horizontalHeader()
        c = h.logicalIndexAt(pos)
        m = QMenu(self)
        if c >= 0:
            hi = self.table.horizontalHeaderItem(c)
            title = hi.text() if hi is not None else ''
            m.addAction('设置本列列宽…「%s」' % title, lambda cc=c: self.set_col_width_dialog(cc))
            m.addAction('本列列宽自适应「%s」' % title, lambda cc=c: self.fit_columns([cc]))
        m.addAction('全部列宽自适应', lambda: self.fit_columns())
        m.addAction('全部行高自适应', self.fit_rows)
        m.addAction('恢复默认行高', self.reset_rows)
        m.addSeparator()
        m.addAction('复制选中单元格  (Ctrl+C)', self.copy_selection)
        m.addAction('复制整张汇总表', self.select_all_copy)
        m.addAction('导出为 Excel…', self.export_excel)
        m.exec_(h.mapToGlobal(pos))

    def corner_menu(self, global_pos):
        m = QMenu(self)
        m.addAction('列宽自适应（按内容）', lambda: self.fit_columns())
        m.addAction('行高自适应（按内容）', self.fit_rows)
        m.addAction('恢复默认行高', self.reset_rows)
        m.addSeparator()
        m.addAction('全选表格', self.table.selectAll)
        m.addAction('复制整张汇总表', self.select_all_copy)
        m.exec_(global_pos)

    def table_menu(self, pos):
        r = self.table.rowAt(pos.y())
        c = self.table.columnAt(pos.x())
        if r >= 0:
            self.table.setCurrentCell(r, max(c, 0))
        m = QMenu(self)
        m.addAction('复制选中单元格  (Ctrl+C)', self.copy_selection)
        m.addAction('复制整张汇总表', self.select_all_copy)
        m.addSeparator()
        if r >= 0:
            m.addAction('设置本行行高…', lambda rr=r: self.set_row_height_dialog(rr))
        if c >= 0:
            m.addAction('设置本列列宽…', lambda cc=c: self.set_col_width_dialog(cc))
        m.addAction('列宽自适应', lambda: self.fit_columns())
        m.addAction('行高自适应', self.fit_rows)
        m.addAction('恢复默认行高', self.reset_rows)
        m.addSeparator()
        m.addAction('刷新汇总', self.refresh)
        m.addAction('导出为 Excel…', self.export_excel)
        m.exec_(self.table.mapToGlobal(pos))

    def select_all_copy(self):
        """全选后复制整张表（含表头与合计行）。"""
        self.table.selectAll()
        self.copy_selection()

    # ---------------- 汇总 ----------------
    def _scope_changed(self, which):
        """两个范围选项互斥，避免叠加后口径看不懂。"""
        if which == 'cur' and self.only_cur.isChecked() and self.only_next.isChecked():
            self.only_next.setChecked(False)
            return
        if which == 'next' and self.only_next.isChecked() and self.only_cur.isChecked():
            self.only_cur.setChecked(False)
            return
        self.refresh()

    def mode_key(self):
        return self.mode.currentData() or 'code'

    def mode_label(self):
        if self.multi:
            names = [self.MODE_COL.get(f, f) for f in self.multi['fields']]
            label = '多条件（%s）' % '+'.join(names)
            if self.multi.get('filters'):
                label += '·%d筛选' % len(self.multi['filters'])
            return label
        return self.mode.currentText()

    def fields(self):
        """当前分组字段列表：单条件 1 个，多条件可多个。"""
        if self.multi:
            return list(self.multi['fields'])
        return [self.mode_key()]

    def show_unit_col(self):
        return 'unit' not in self.fields()

    def headers(self):
        names = [self.MODE_COL.get(f, f) for f in self.fields()]
        if self.show_unit_col():
            names.append('单位')
        return names + ['合计', '行数']

    @staticmethod
    def row_field(row, section, key):
        """取一行在指定字段上的显示值（与单条件模式口径完全一致）。

        V5.1：走统一显示口径 cell_display_text——明细子目里标识列写了
        公式时取算出来的结果，而不是公式原文（否则分组会把「=1+1」
        单独分成一组，而不是按算出来的值分组）。
        """
        if key == 'section':
            return section.name or '（未命名分部）'
        text = str(cell_display_text(row, key) or '').strip()
        if text:
            return text
        return {'code': '（无编号）', 'name': '（未命名）',
                'part': '（无部位）', 'unit': '（无单位）'}.get(key, '（空）')

    def pass_filters(self, row, section):
        """多条件模式的筛选：每条条件按 字段/关系/值 判断，再按 全部/任一 合并。"""
        multi = self.multi
        if not multi or not multi.get('filters'):
            return True
        return match_filters(lambda f: self.row_field(row, section, f),
                             multi['filters'], multi.get('match_all', True))

    def open_multi_dialog(self):
        dlg = MultiSummaryDialog(self, self.multi)
        if dlg.exec_() != QDialog.Accepted:
            return
        cfg = dlg.config()
        if cfg is None:
            return
        self.multi = cfg
        self.btn_clear_multi.setVisible(True)
        self.btn_multi.setText('多条件✓')
        self.refresh()

    def clear_multi(self, refresh=True):
        """恢复原有单条件汇总。"""
        if self.multi:
            self.multi = None
            self.btn_clear_multi.setVisible(False)
            self.btn_multi.setText('多条件…')
        if refresh:
            self.refresh()

    def collect(self):
        """按当前设置收集分组结果：[(分组值元组, 单位, 合计, 行数), ...]"""
        proj = getattr(self.win, 'project', None)
        if proj is None:
            return []
        sec = getattr(self.win, 'current_section', None)
        if self.only_next.isChecked() and sec is not None:
            unit = unit_level_section(sec)
            sections = list(unit.children) if unit is not None else []
        elif self.only_cur.isChecked() and sec is not None:
            sections = list(sec.iter_self_and_desc())
        else:
            sections = proj.all_sections()
        fields = self.fields()
        show_unit = self.show_unit_col()
        groups = {}
        for s in sections:
            for r in s.rows:
                if getattr(r, 'no_count', False) or r.value is None:
                    continue
                if not self.pass_filters(r, s):
                    continue
                unit = (getattr(r, 'unit', '') or '').strip()
                keys = tuple(self.row_field(r, s, f) for f in fields)
                g = groups.setdefault((keys, unit if show_unit else ''), [0.0, 0])
                g[0] += float(r.value)
                g[1] += 1
        rows = [(k, u, v[0], v[1]) for (k, u), v in groups.items()]
        # V5.0：分组里带「分部」时，分部按树顺序排在最前，同分部的组连成一块
        sec_index = {s.name: i for i, s in enumerate(sections)}
        rows.sort(key=lambda t: summary_sort_key(fields, t[0], sec_index, t[2]))
        return rows

    def refresh(self):
        rows = self.collect()
        was_empty = self.table.rowCount() == 0
        self._groups = rows
        total = sum(r[2] for r in rows)
        cnt = sum(r[3] for r in rows)
        self._total = (total, cnt)
        self._units = {r[1] for r in rows if r[1]}
        prec = getattr(self.win, 'precision', 3)
        heads = self.headers()
        ncol = len(heads)
        nkeys = len(self.fields())
        show_unit = self.show_unit_col()
        idx_unit = nkeys if show_unit else -1
        idx_total, idx_cnt = ncol - 2, ncol - 1
        self.table.setColumnCount(ncol)
        self.table.setHorizontalHeaderLabels(heads)
        hh = self.table.horizontalHeader()
        defaults = (160, 42, 84, 40, 90, 90)
        for c in range(ncol):
            hh.setSectionResizeMode(c, QHeaderView.Interactive)
            saved = self._col_widths.get(heads[c])
            if saved:
                self.table.setColumnWidth(c, int(saved))
            elif c < len(defaults):
                self.table.setColumnWidth(c, defaults[c])
        self.table.setRowCount(0)
        for keys, u, val, n in rows:
            r = self.table.rowCount()
            self.table.insertRow(r)
            cells = list(keys) + ([u] if show_unit else []) + [
                fmt_num(val, precision_for_unit(u, prec)), str(n)]
            for j, text in enumerate(cells):
                it = QTableWidgetItem(text)
                if j < nkeys:
                    it.setToolTip(text)
                if j == idx_total:
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                elif j in (idx_cnt, idx_unit):
                    it.setTextAlignment(Qt.AlignCenter)
                self.table.setItem(r, j, it)
        # 合计行
        if rows:
            r = self.table.rowCount()
            self.table.insertRow(r)
            unit = (list(self._units)[0] if len(self._units) == 1 else '')
            mixed = len(self._units) > 1
            cells = ['合计（%d 项）' % len(rows)] + [''] * (nkeys - 1)
            if show_unit:
                cells.append(unit)
            cells += ['—' if mixed else fmt_num(total, precision_for_unit(unit, prec)),
                      str(cnt)]
            for j, text in enumerate(cells):
                it = QTableWidgetItem(text)
                it.setFont(QFont('微软雅黑', 9, QFont.Bold))
                it.setBackground(QBrush(QColor('#f5e6a8')))
                if j == idx_total:
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    it.setToolTip('多种单位不能直接相加，请按单位分别看各行' if mixed else '')
                elif j in (idx_cnt, idx_unit):
                    it.setTextAlignment(Qt.AlignCenter)
                self.table.setItem(r, j, it)
        self.lbl_info.setText('%d 项 / %d 行' % (len(rows), cnt))
        if not rows and self.only_next.isChecked():
            u = unit_level_section(getattr(self.win, 'current_section', None))
            if u is None:
                self.lbl_info.setText('请先选中单位工程节点或其下级表')
        # 行高默认自适应；列宽只在第一次有数据时自适应（之后保留用户手动拖的宽度）
        if rows:
            self.fit_rows()
            if was_empty:
                unsaved = [c for c, h in enumerate(heads) if h not in self._col_widths]
                if unsaved:
                    self.fit_columns(unsaved)
        self.btn_export.setEnabled(bool(rows))
        self.btn_copy.setEnabled(bool(rows))
        self.win.lbl_status.setText('分类汇总（%s）：%d 项，%d 行'
                                    % (self.mode_label(), len(rows), cnt))

    # ---------------- 导出 / 复制 ----------------
    def as_matrix(self):
        data = [self.headers()]
        nkeys = len(self.fields())
        show_unit = self.show_unit_col()
        prec = getattr(self.win, 'precision', 3)
        for keys, u, val, n in self._groups:
            data.append(list(keys) + ([u] if show_unit else []) +
                        [fmt_num(val, precision_for_unit(u, prec)), n])
        if self._groups:
            unit = (list(self._units)[0] if len(self._units) == 1 else '')
            mixed = len(self._units) > 1
            tail = ['—' if mixed else fmt_num(self._total[0],
                                             precision_for_unit(unit, prec)),
                    self._total[1]]
            cells = ['合计（%d 项）' % len(self._groups)] + [''] * (nkeys - 1)
            if show_unit:
                cells.append(unit)
            data.append(cells + tail)
        return data

    def copy_to_clipboard(self):
        if not self._groups:
            QMessageBox.information(self, APP_NAME, '当前没有可汇总的数据。')
            return
        text = '\n'.join('\t'.join(str(c) for c in row) for row in self.as_matrix())
        QApplication.clipboard().setText(text)
        self.win.status.showMessage('汇总表已复制到剪贴板', 3000)

    def export_excel(self):
        if not self._groups:
            QMessageBox.information(self, APP_NAME, '当前没有可汇总的数据。')
            return
        name = (getattr(self.win.project, 'name', '') or '工程量') + '-%s汇总.xlsx' % self.mode_label()
        path, _ = QFileDialog.getSaveFileName(self, '导出分类汇总', name,
                                              'Excel 文件 (*.xlsx);;所有文件 (*)')
        if not path:
            return
        if not path.lower().endswith('.xlsx'):
            path += '.xlsx'
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
            from openpyxl.utils import get_column_letter
            wb = Workbook()
            ws = wb.active
            ws.title = self.mode_label()[:31]
            data = self.as_matrix()
            ncol = len(data[0])
            nkeys = len(self.fields())
            thin = Side(style='thin', color='B0B0B0')
            border = Border(left=thin, right=thin, top=thin, bottom=thin)
            ws.append([(getattr(self.win.project, 'name', '') or '工程量计算书')
                       + ' — ' + self.mode_label() + '汇总'])
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
            ws.cell(row=1, column=1).font = Font(bold=True, size=13)
            ws.cell(row=1, column=1).alignment = Alignment(horizontal='center', vertical='center')
            ws.row_dimensions[1].height = 26
            for j, cell_text in enumerate(data[0], start=1):
                c = ws.cell(row=2, column=j, value=cell_text)
                c.font = Font(bold=True)
                c.alignment = Alignment(horizontal='center', vertical='center')
                c.fill = PatternFill('solid', fgColor='F0E6C8')
                c.border = border
            for i, row in enumerate(data[1:], start=3):
                for j, cell_text in enumerate(row, start=1):
                    c = ws.cell(row=i, column=j, value=cell_text)
                    c.border = border
                    ha = ('right' if j == ncol - 1 else
                          ('center' if j == ncol or j == nkeys + 1 else 'left'))
                    c.alignment = Alignment(horizontal=ha, vertical='center')
                if i == 2 + len(self._groups):
                    for j in range(1, ncol + 1):
                        ws.cell(row=i, column=j).font = Font(bold=True)
                    ws.cell(row=i, column=1).fill = PatternFill('solid', fgColor='FFF2A8')
            for j in range(1, ncol + 1):
                letter = get_column_letter(j)
                ws.column_dimensions[letter].width = (30 if j <= nkeys else
                                                      (10 if j == nkeys + 1 else 14 if j == ncol - 1 else 8))
            ws.freeze_panes = 'A3'
            wb.save(path)
        except Exception as e:
            QMessageBox.critical(self, '导出失败', str(e))
            return
        self.win.status.showMessage('已导出：' + os.path.basename(path), 5000)
        if QMessageBox.question(self, '导出成功', '已生成：\n%s\n\n是否立即打开？' % path,
                                QMessageBox.Yes | QMessageBox.No,
                                QMessageBox.Yes) == QMessageBox.Yes:
            try:
                os.startfile(path)
            except Exception:
                pass




class UnitSummaryWidget(QWidget):
    """单位工程工作区：把该单位工程直接下级表的汇总当成一张表来看。

    V4.2：选中单位工程节点时替换主表格，第一列自动编号；分组列沿用
    「分类汇总」里设定的列名，导出 / 复制 / 打印都针对这张汇总表。
    """

    def __init__(self, win, parent=None):
        super().__init__(parent)
        self.win = win
        self._matrix = []
        self._groups = []
        self._col_widths = {}
        self.multi = None                 # None=单条件；dict=多字段/多筛选（V4.3）

        v = QVBoxLayout(self)
        v.setContentsMargins(2, 2, 2, 2)
        v.setSpacing(3)
        bar = QHBoxLayout()
        bar.setSpacing(4)
        bar.addWidget(QLabel('汇总方式：'))
        self.cb_group = QComboBox()
        self.cb_group.setToolTip('按哪一列把下级计算结果分组（与分类汇总窗口同一口径）')
        self._fill_group_choices()
        self.cb_group.currentIndexChanged.connect(self._on_group_changed)
        bar.addWidget(self.cb_group, 1)
        self.btn_multi = QPushButton('多条件…')
        self.btn_multi.setToolTip('多个分组字段（可含自定义列）+ 多条筛选条件')
        self.btn_multi.setStyleSheet('QPushButton { padding:3px 6px; font-size:9pt; }')
        self.btn_multi.clicked.connect(self.open_multi_dialog)
        bar.addWidget(self.btn_multi)
        self.btn_clear_multi = QPushButton('单条件')
        self.btn_clear_multi.setToolTip('清除多条件，恢复按左侧下拉单列汇总')
        self.btn_clear_multi.setStyleSheet('QPushButton { padding:3px 6px; font-size:9pt; }')
        self.btn_clear_multi.setVisible(False)
        # clicked 带 checked(bool) 参数，不能直接连 clear_multi（否则 refresh=False）
        self.btn_clear_multi.clicked.connect(lambda _c=False: self.clear_multi())
        bar.addWidget(self.btn_clear_multi)
        b_exp = QPushButton('导出表格')
        b_exp.setToolTip('把当前单位工程汇总表导出为 Excel')
        b_exp.clicked.connect(self.export_excel)
        b_cp = QPushButton('复制')
        b_cp.setToolTip('复制整张汇总表（可直接粘到 WPS / Excel）')
        b_cp.clicked.connect(self.copy_to_clipboard)
        b_pv = QPushButton('打印预览')
        b_pv.clicked.connect(self.print_preview)
        b_pr = QPushButton('打印…')
        b_pr.clicked.connect(self.print_)
        for b in (b_exp, b_cp, b_pv, b_pr):
            b.setStyleSheet('QPushButton { padding:3px 7px; font-size:9pt; }')
            bar.addWidget(b)
        v.addLayout(bar)

        self.table = QTableWidget(0, 1)
        self.table.verticalHeader().setVisible(False)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setAlternatingRowColors(True)
        self.table.setWordWrap(False)
        self.table.setStyleSheet('QTableWidget::item { padding:2px 4px; }')
        self.table.horizontalHeader().setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.horizontalHeader().sectionResized.connect(self._on_col_resized)
        v.addWidget(self.table, 1)
        self.lbl = QLabel('')
        self.lbl.setStyleSheet('color:#666; font-size:9pt;')
        v.addWidget(self.lbl)

    # ---------------- 数据 ----------------
    def _fill_group_choices(self):
        keep = self.cb_group.currentData() if hasattr(self, 'cb_group') else None
        self.cb_group.blockSignals(True)
        self.cb_group.clear()
        for key, label in SummaryPanel.MODES:
            self.cb_group.addItem(label.replace('按', ''), key)
        seen = set(str(self.cb_group.itemData(i))
                   for i in range(self.cb_group.count()))
        for cd in (getattr(self.win.project, 'all_columns', lambda: [])() or []):
            key = str(cd.get('key', ''))
            if not key or cd.get('builtin') or key in seen:
                continue
            self.cb_group.addItem(str(cd.get('title', '列')), key)
            seen.add(key)
        if keep:
            idx = self.cb_group.findData(keep)
            if idx >= 0:
                self.cb_group.setCurrentIndex(idx)
        elif self.cb_group.findData('section') >= 0:
            self.cb_group.setCurrentIndex(self.cb_group.findData('section'))
        self.cb_group.blockSignals(False)

    def group_key(self):
        return self.cb_group.currentData() or 'section'

    def mode_key(self):
        """与分类汇总面板同名方法：多条件对话框用它取默认分组字段。"""
        return self.group_key()

    # ---------------- 分组字段 / 多条件（V4.3） ----------------
    def field_choices(self):
        """可选的分组字段：内置 5 项 + 项目自定义列。"""
        out = [(key, label.replace('按', '')) for key, label in SummaryPanel.MODES]
        seen = set(k for k, _l in out)
        for cd in (getattr(self.win.project, 'all_columns', lambda: [])() or []):
            key = str(cd.get('key', ''))
            if not key or cd.get('builtin') or key in seen:
                continue
            out.append((key, str(cd.get('title', '列'))))
            seen.add(key)
        return out

    def field_label(self, key):
        for k, label in self.field_choices():
            if k == key:
                return label
        return SummaryPanel.MODE_COL.get(key, key)

    def group_fields(self):
        """当前分组字段列表：单条件 1 个，多条件可多个。"""
        if self.multi:
            return [f for f in (self.multi.get('fields') or []) if f]
        return [self.group_key()]

    def group_label(self):
        """当前汇总方式的名称（多条件时为「多条件（…）」）。"""
        if self.multi:
            names = [self.field_label(f) for f in self.group_fields()]
            label = '多条件（%s）' % '+'.join(names)
            if self.multi.get('filters'):
                label += '·%d筛选' % len(self.multi['filters'])
            return label
        return self.cb_group.currentText()

    def show_unit_col(self):
        """单位已作为分组字段时就不再单列「单位」列。"""
        return 'unit' not in self.group_fields()

    def _on_group_changed(self, _i):
        """下拉换列 = 放弃多条件（与分类汇总面板口径一致）。"""
        if self.multi:
            self.clear_multi(refresh=False)
        self.refresh()

    def open_multi_dialog(self):
        dlg = MultiSummaryDialog(self, self.multi, fields=self.field_choices())
        if dlg.exec_() != QDialog.Accepted:
            return
        cfg = dlg.config()
        if cfg is None:
            return
        self.multi = cfg
        self.btn_clear_multi.setVisible(True)
        self.btn_multi.setText('多条件✓')
        self.refresh()

    def clear_multi(self, refresh=True):
        """恢复单列汇总。"""
        if self.multi:
            self.multi = None
            self.btn_clear_multi.setVisible(False)
            self.btn_multi.setText('多条件…')
        if refresh:
            self.refresh()

    def pass_filters(self, row, sec):
        """多条件筛选：字段取值与分组一致（含自定义列）。"""
        multi = self.multi
        if not multi or not multi.get('filters'):
            return True
        return match_filters(lambda f: self._field_text(row, sec, f),
                             multi['filters'], multi.get('match_all', True))

    @staticmethod
    def _field_text(row, sec, key):
        if key in ('code', 'name', 'part', 'unit', 'remark', 'formula', 'section'):
            return SummaryPanel.row_field(row, sec, key)
        v = (getattr(row, 'custom', {}) or {}).get(key, '')
        return str(v).strip() or '（空）'

    def collect(self):
        """当前单位工程的直接下级表数据，按设定列（或多条件）分组（明细表不参与）。"""
        sec = getattr(self.win, 'current_section', None)
        unit = unit_level_section(sec)
        if unit is None or sec is not unit:
            return []
        fields = self.group_fields()
        show_unit = self.show_unit_col()
        groups = {}
        for s in unit.children:
            for r in s.rows:
                if (getattr(r, 'total_row', False) or getattr(r, 'no_count', False)
                        or r.value is None):
                    continue
                if not self.pass_filters(r, s):
                    continue
                u = (getattr(r, 'unit', '') or '').strip()
                keys = tuple(self._field_text(r, s, f) for f in fields)
                g = groups.setdefault((keys, u if show_unit else ''), [0.0, 0])
                g[0] += float(r.value)
                g[1] += 1
        rows = [(k, u, val, n) for (k, u), val_n in groups.items()
                for val, n in [val_n]]
        # V5.0：分组里带「分部」时，分部按树顺序排在最前，同分部的组连成一块
        #        （以前一律按合计降序，同一分部被拆得到处都是，看着"汇总量是乱的"）
        sec_index = {s.name: i for i, s in enumerate(unit.children)}
        rows.sort(key=lambda t: summary_sort_key(fields, t[0], sec_index, t[2]))
        return rows

    def headers(self):
        heads = ['序号'] + [self.field_label(f) for f in self.group_fields()]
        if self.show_unit_col():
            heads.append('单位')
        heads += ['合计', '行数']
        return heads

    def as_matrix(self):
        """含表头与合计行的完整矩阵（导出 / 复制 / 打印共用）。"""
        data = [self.headers()]
        show_unit = self.show_unit_col()
        nkeys = len(self.group_fields())
        prec = getattr(self.win, 'precision', 3)
        total = 0.0
        cnt = 0
        for i, (keys, u, val, n) in enumerate(self._groups, 1):
            cells = [i] + list(keys)
            if show_unit:
                cells.append(u)
            cells += [fmt_num(val, precision_for_unit(u, prec)), n]
            data.append(cells)
            total += val
            cnt += n
        if self._groups:
            units = set(u for _k, u, _v, _n in self._groups if u)
            unit = next(iter(units)) if len(units) == 1 else ''
            cells = ['合计'] + [''] * nkeys
            if show_unit:
                cells.append('')
            cells += ['—' if len(units) > 1 else fmt_num(total, precision_for_unit(unit, prec)),
                      cnt]
            data.append(cells)
        return data

    # ---------------- 显示 ----------------
    def refresh(self):
        self._fill_group_choices()
        self._groups = self.collect()
        matrix = self.as_matrix()
        self._matrix = matrix
        heads = matrix[0]
        self.table.setColumnCount(len(heads))
        self.table.setHorizontalHeaderLabels(heads)
        hh = self.table.horizontalHeader()
        nkeys = len(self.group_fields())
        defaults = [58] + [170] * nkeys + ([70] if self.show_unit_col() else []) + [110, 60]
        for c in range(len(heads)):
            hh.setSectionResizeMode(c, QHeaderView.Interactive)
            if heads[c] in self._col_widths:
                self.table.setColumnWidth(c, int(self._col_widths[heads[c]]))
            else:
                self.table.setColumnWidth(c, defaults[c] if c < len(defaults) else 100)
        self.table.setRowCount(0)
        for ri, cells in enumerate(matrix[1:]):
            r = self.table.rowCount()
            self.table.insertRow(r)
            is_total = bool(self._groups) and ri == len(self._groups)
            for ci, text in enumerate(cells):
                it = QTableWidgetItem(str(text))
                if ci == 0:
                    it.setTextAlignment(Qt.AlignCenter)
                elif ci == len(heads) - 2:
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                elif ci == len(heads) - 1:
                    it.setTextAlignment(Qt.AlignCenter)
                if is_total:
                    it.setFont(QFont('微软雅黑', 9, QFont.Bold))
                    it.setBackground(QBrush(QColor('#f5e6a8')))
                    it.setToolTip('不同单位不能直接相加' if str(cells[-2]) == '—' else '')
                self.table.setItem(r, ci, it)
        sec = getattr(self.win, 'current_section', None)
        self.lbl.setText('%s：%s，%d 项 / %d 行（仅直接下级，明细表除外）' %
                         (getattr(sec, 'name', '单位工程'), self.group_label(),
                          len(self._groups),
                          sum(n for _k, _u, _v, n in self._groups)))

    def _on_col_resized(self, col, _old, new):
        try:
            title = self.table.horizontalHeaderItem(col).text()
            self._col_widths[title] = new
        except Exception:
            pass

    # ---------------- 导出 / 复制 / 打印 ----------------
    def copy_to_clipboard(self):
        if not self._groups:
            QMessageBox.information(self, APP_NAME, '当前汇总表没有数据。')
            return
        QApplication.clipboard().setText(
            '\n'.join('\t'.join(str(c) for c in row) for row in self._matrix))
        self.win.status.showMessage('单位工程汇总表已复制到剪贴板', 3000)

    def export_excel(self):
        if not self._groups:
            QMessageBox.information(self, APP_NAME, '当前汇总表没有数据。')
            return
        sec = getattr(self.win, 'current_section', None)
        label = self.group_label()
        name = '%s-%s汇总.xlsx' % (getattr(sec, 'name', '单位工程'), label)
        path, _ = QFileDialog.getSaveFileName(self, '导出单位工程汇总表', name,
                                              'Excel 文件 (*.xlsx);;所有文件 (*)')
        if not path:
            return
        if not path.lower().endswith('.xlsx'):
            path += '.xlsx'
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
            from openpyxl.utils import get_column_letter
            wb = Workbook()
            ws = wb.active
            ws.title = (label + '汇总')[:31]
            thin = Side(style='thin', color='B0B0B0')
            border = Border(left=thin, right=thin, top=thin, bottom=thin)
            data = self._matrix
            ncols = len(data[0])
            nkeys = len(self.group_fields())
            ws.append(['%s — %s汇总' % (getattr(sec, 'name', '单位工程'), label)])
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
            ws.cell(row=1, column=1).font = Font(bold=True, size=13)
            ws.cell(row=1, column=1).alignment = Alignment(horizontal='center')
            # 第 2 行是表头，第 3 行起才是数据（与分类汇总导出保持一致）
            for ci, val in enumerate(data[0], start=1):
                c = ws.cell(row=2, column=ci, value=val)
                c.font = Font(bold=True)
                c.fill = PatternFill('solid', fgColor='F0E6C8')
                c.border = border
                c.alignment = Alignment(horizontal='center')
            for ri, row in enumerate(data[1:], start=3):
                for ci, val in enumerate(row, start=1):
                    c = ws.cell(row=ri, column=ci, value=val)
                    c.border = border
                    c.alignment = Alignment(horizontal=('right' if ci == ncols - 1
                                                        else 'center' if ci in (1, ncols)
                                                        else 'left'))
                    if ri == len(data) + 1:
                        c.font = Font(bold=True)
                        c.fill = PatternFill('solid', fgColor='FFF2A8')
            for ci in range(1, ncols + 1):
                width = 8 if ci == 1 else (24 if ci <= nkeys + 1 else 14)
                if ci > nkeys + 1 and ci == ncols:
                    width = 8
                ws.column_dimensions[get_column_letter(ci)].width = width
            ws.freeze_panes = 'A3'
            wb.save(path)
        except Exception as e:
            QMessageBox.critical(self, '导出失败', str(e))
            return
        self.win.status.showMessage('已导出：' + os.path.basename(path), 5000)
        if QMessageBox.question(self, '导出成功', '已生成：\n%s\n\n是否立即打开？' % path,
                                QMessageBox.Yes | QMessageBox.No,
                                QMessageBox.No) == QMessageBox.Yes:
            try:
                os.startfile(path)
            except Exception:
                pass

    def _html(self):
        from html import escape
        sec = getattr(self.win, 'current_section', None)
        title = '%s — %s汇总（直接下级，明细表除外）' % (
            getattr(sec, 'name', '单位工程'), self.group_label())
        parts = ['<html><head><meta charset="utf-8"></head><body>',
                 '<h3 style="text-align:center">%s</h3>' % escape(title),
                 '<table border="1" cellspacing="0" cellpadding="4" '
                 'style="border-collapse:collapse;width:100%;">']
        for ri, row in enumerate(self._matrix):
            parts.append('<tr>')
            for cell in row:
                tag = 'th' if ri == 0 else 'td'
                style = ('background:#f0e6c8;font-weight:bold;' if ri == 0 else
                         ('background:#fff2a8;font-weight:bold;' if ri == len(self._matrix) - 1
                          else ''))
                parts.append('<%s style="%s">%s</%s>' %
                             (tag, style, escape(str(cell)), tag))
            parts.append('</tr>')
        parts.append('</table></body></html>')
        return ''.join(parts)

    def _document(self):
        from PyQt5.QtGui import QTextDocument
        doc = QTextDocument()
        doc.setHtml(self._html())
        return doc

    def print_preview(self):
        if not self._groups:
            QMessageBox.information(self, APP_NAME, '当前汇总表没有数据。')
            return
        try:
            from PyQt5.QtPrintSupport import QPrintPreviewDialog
            from ui_report import localize_print_preview
        except Exception as e:
            QMessageBox.warning(self, APP_NAME, '缺少打印组件：%s' % e)
            return
        doc = self._document()
        dlg = QPrintPreviewDialog(self.win.make_printer(), self)
        dlg.setWindowTitle('打印预览——单位工程汇总表')
        dlg.paintRequested.connect(doc.print_)
        localize_print_preview(dlg)
        dlg.exec_()

    def print_(self):
        """真实打印：页码范围交给 QTextDocument.print_()（原生框会写回 from/to）。"""
        if not self._groups:
            QMessageBox.information(self, APP_NAME, '当前汇总表没有数据。')
            return
        try:
            from PyQt5.QtPrintSupport import QPrintDialog
        except Exception as e:
            QMessageBox.warning(self, APP_NAME, '缺少打印组件：%s' % e)
            return
        printer = self.win.make_printer()
        dlg = QPrintDialog(printer, self)
        dlg.setWindowTitle('打印单位工程汇总表')
        self.win.prefill_print_dialog(dlg)
        if dlg.exec_() != QDialog.Accepted:
            return
        self._document().print_(printer)
        self.win.status.showMessage('已发送到打印机：单位工程汇总表', 4000)


class SummaryDialog(QDialog):
    """分类汇总弹窗（V3.7.0）。

    分类汇总不再常驻右侧，改为独立窗口：右键点单元格、或点 Ribbon 的“数据汇总”
    都会弹出这里；关掉窗口后面板回到原位（隐藏状态）。

    V4.3：补齐窗口控制——顶部有「最大化 / 还原」「返回主窗口」按钮，系统标题栏
    也带最小化 / 最大化按钮。以前一旦被最大化就没人能还原，主窗口的导航栏
    （Ribbon、左侧项目树）全被这个窗口挡住，点都没法点。
    """

    def __init__(self, win, parent=None):
        super().__init__(parent or win)
        self.win = win
        self.setWindowTitle('分类汇总')
        self.setMinimumSize(720, 480)
        self.resize(880, 600)
        # 系统标题栏也要有最小化 / 最大化（还原）按钮
        try:
            self.setWindowFlags(self.windowFlags() | Qt.WindowMinimizeButtonHint |
                                Qt.WindowMaximizeButtonHint)
        except Exception:
            pass
        lay = QVBoxLayout(self)
        lay.setContentsMargins(6, 6, 6, 6)
        lay.setSpacing(4)

        # ===== 顶部控制条 =====
        bar = QHBoxLayout()
        bar.setSpacing(4)
        lb = QLabel('分类汇总')
        lb.setStyleSheet('font-weight:600; color:#4a4020;')
        bar.addWidget(lb)
        self.lbl_tip = QLabel('')
        self.lbl_tip.setStyleSheet('color:#8a8a8a; font-size:9pt;')
        bar.addWidget(self.lbl_tip, 1)
        self.btn_max = QPushButton('最大化')
        self.btn_max.setToolTip('让汇总窗口占满屏幕；再点一次还原')
        self.btn_max.clicked.connect(self.toggle_max)
        self.btn_back = QPushButton('返回主窗口')
        self.btn_back.setToolTip('关掉本窗口并回到主界面（左侧导航与功能区都能用了）')
        self.btn_back.clicked.connect(self.back_to_main)
        for b in (self.btn_max, self.btn_back):
            b.setStyleSheet('QPushButton { padding:3px 7px; font-size:9pt; }')
            bar.addWidget(b)
        lay.addLayout(bar)

        # 直接把主窗口那块面板搬过来用，刷新、导出、复制都还是同一份数据
        self.panel = win.summary_panel
        self.panel.setParent(self)
        self.panel.btn_fold.setVisible(False)
        # 面板头部的 ⤢ 在弹窗里改为控制本窗口（不再隐藏，用户才有"最大化"入口）
        try:
            self.panel.btn_max.clicked.disconnect()
        except Exception:
            pass
        self.panel.btn_max.clicked.connect(self.toggle_max)
        self.panel.btn_max.setToolTip('最大化 / 还原本汇总窗口')
        lay.addWidget(self.panel, 1)
        self.panel.setVisible(True)
        self.panel.refresh()
        self._sync_max_btn()

    # ---------------- 窗口控制 ----------------
    def toggle_max(self):
        """最大化 / 还原汇总窗口（顶部按钮、面板 ⤢、系统标题栏都走这里）。"""
        try:
            if self.isMaximized():
                self.showNormal()
            else:
                self.showMaximized()
        except Exception:
            pass
        self._sync_max_btn()

    def _sync_max_btn(self):
        """按当前窗口状态刷新按钮文字与提示。"""
        try:
            mx = self.isMaximized()
            self.btn_max.setText('还原' if mx else '最大化')
            self.panel.btn_max.setText('⤡' if mx else '⤢')
            self.lbl_tip.setText('已最大化，点「还原」可恢复窗口大小' if mx else '')
        except Exception:
            pass

    def changeEvent(self, ev):
        super().changeEvent(ev)
        if ev.type() == QEvent.WindowStateChange:
            self._sync_max_btn()

    def back_to_main(self):
        """回到主窗口：关掉汇总窗并把主窗口顶到前面（导航栏 / Ribbon 恢复可用）。"""
        self.hide()
        try:
            self.win.showNormal()
            self.win.raise_()
            self.win.activateWindow()
        except Exception:
            pass

    def done(self, result):
        # 汇总面板一直留在窗口里，关闭弹窗只是隐藏它（数据不丢）
        QDialog.done(self, result)


class MultiSummaryDialog(QDialog):
    """多条件汇总设置：多个分组字段 + 多条筛选条件（满足全部 / 满足任一）。"""

    OPS = [('contains', '包含'), ('not_contains', '不包含'), ('eq', '等于'),
           ('ne', '不等于'), ('empty', '为空'), ('not_empty', '不为空')]

    def __init__(self, panel, current=None, parent=None, fields=None):
        super().__init__(parent or panel)
        self.setWindowTitle('多条件汇总设置')
        self.resize(520, 420)
        self._rows = []
        # 可选的分组 / 筛选字段：默认内置 5 项；单位工程汇总可传入自定义列
        self._field_list = list(fields) if fields else list(SummaryPanel.MODES)
        v = QVBoxLayout(self)

        gb = QGroupBox('分组字段（至少选一个，可多选）')
        gbl = QVBoxLayout(gb)
        self.checks = {}
        grid = QGridLayout()
        for i, (key, label) in enumerate(self._field_list):
            cb = QCheckBox(label)
            self.checks[key] = cb
            grid.addWidget(cb, i // 3, i % 3)
        gbl.addLayout(grid)
        v.addWidget(gb)

        gb2 = QGroupBox('筛选条件（可留空，表示不筛选）')
        g2 = QVBoxLayout(gb2)
        self.cond_host = QWidget()
        self.cond_layout = QVBoxLayout(self.cond_host)
        self.cond_layout.setContentsMargins(0, 0, 0, 0)
        self.cond_layout.setSpacing(3)
        g2.addWidget(self.cond_host)
        bar = QHBoxLayout()
        b_add = QPushButton('+ 添加条件')
        b_add.clicked.connect(self.add_condition)
        bar.addWidget(b_add)
        bar.addStretch(1)
        g2.addLayout(bar)
        v.addWidget(gb2)

        match = QHBoxLayout()
        self.rb_all = QRadioButton('满足全部条件（AND）')
        self.rb_any = QRadioButton('满足任一条件（OR）')
        bg = QButtonGroup(self)
        bg.addButton(self.rb_all)
        bg.addButton(self.rb_any)
        self.rb_all.setChecked(True)
        match.addWidget(self.rb_all)
        match.addWidget(self.rb_any)
        match.addStretch(1)
        v.addLayout(match)

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText('确定')
        bb.button(QDialogButtonBox.Cancel).setText('取消')
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        v.addWidget(bb)

        current = current or {}
        default_field = self._default_field(panel)
        for key in (current.get('fields') or [default_field]):
            if key in self.checks:
                self.checks[key].setChecked(True)
        self.rb_all.setChecked(current.get('match_all', True))
        self.rb_any.setChecked(not current.get('match_all', True))
        for field, op, value in (current.get('filters') or []):
            self.add_condition(field, op, value)
        if not self._rows:
            self.add_condition()

    def _default_field(self, panel):
        """默认勾选的分组字段（取调用方的当前分组列）。"""
        for name in ('mode_key', 'group_key'):
            fn = getattr(panel, name, None)
            if callable(fn):
                try:
                    key = fn()
                    if key:
                        return key
                except Exception:
                    pass
        return 'code'

    def add_condition(self, field='code', op='contains', value=''):
        """添加一行筛选条件；信号连 lambda 时前三个参数有默认值，可直接当槽用。"""
        row = QWidget()
        h = QHBoxLayout(row)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(4)
        cb_field = QComboBox()
        for key, label in self._field_list:
            cb_field.addItem(label, key)
        idx = cb_field.findData(field if isinstance(field, str) else 'code')
        cb_field.setCurrentIndex(max(0, idx))
        cb_op = QComboBox()
        for key, label in self.OPS:
            cb_op.addItem(label, key)
        idx = cb_op.findData(op if isinstance(op, str) else 'contains')
        cb_op.setCurrentIndex(max(0, idx))
        ed = QLineEdit(value if isinstance(value, str) else '')
        ed.setPlaceholderText('关键词（为空/不为空可留空）')
        btn = QToolButton()
        btn.setText('×')
        btn.setToolTip('删除此条件')
        btn.setAutoRaise(True)
        btn.clicked.connect(lambda: self.remove_condition(row))
        h.addWidget(cb_field)
        h.addWidget(cb_op)
        h.addWidget(ed, 1)
        h.addWidget(btn)
        self.cond_layout.addWidget(row)
        self._rows.append((row, cb_field, cb_op, ed))
        return row

    def remove_condition(self, row):
        for i, item in enumerate(self._rows):
            if item[0] is row:
                self._rows.pop(i)
                self.cond_layout.removeWidget(row)
                row.setParent(None)
                row.deleteLater()
                break

    def config(self):
        fields = [key for key, cb in self.checks.items() if cb.isChecked()]
        if not fields:
            QMessageBox.information(self, APP_NAME, '请至少选择一个分组字段。')
            return None
        filters = []
        for _row, cb_field, cb_op, ed in self._rows:
            val = ed.text().strip()
            op = cb_op.currentData()
            if op in ('empty', 'not_empty') or val:
                filters.append((cb_field.currentData(), op, val))
        return {'fields': fields, 'filters': filters,
                'match_all': self.rb_all.isChecked()}


class FindDialog(QDialog):
    """查找：可按 编号 / 项目名称 / 单位 / 部位 / 计算公式 / 备注 查找，
    也可以直接用“全部字段（自定义关键词）”搜任意文字。

    命中后自动切到对应分部、选中并滚动到该行，方便连续查找。
    """

    FIELDS = [('all', '全部字段（自定义关键词）'), ('code', '编号'), ('name', '项目名称'),
              ('part', '部位'), ('unit', '单位'), ('formula', '计算公式'),
              ('remark', '备注')]

    def __init__(self, win):
        super().__init__(win)
        self.win = win
        self.setWindowTitle('查找')
        self.setWindowFlag(Qt.Tool, True)
        self.setMinimumWidth(520)
        self._hits = []
        self._idx = -1
        self._sig = None

        v = QVBoxLayout(self)
        v.setContentsMargins(10, 8, 10, 8)
        v.setSpacing(6)

        row1 = QHBoxLayout()
        row1.setSpacing(6)
        row1.addWidget(QLabel('关键词：'))
        self.kw = QLineEdit()
        self.kw.setPlaceholderText('输入要查找的文字（如 C30、混凝土、m3、外墙…）')
        self.kw.setClearButtonEnabled(True)
        row1.addWidget(self.kw, 1)
        v.addLayout(row1)

        row2 = QHBoxLayout()
        row2.setSpacing(6)
        row2.addWidget(QLabel('查找范围：'))
        self.field = QComboBox()
        for k, label in self.FIELDS:
            self.field.addItem(label, k)
        self.field.setMinimumWidth(170)
        row2.addWidget(self.field)
        self.scope = QComboBox()
        self.scope.addItem('全部单项工程', 'all')
        self.scope.addItem('当前分部（含下级）', 'cur')
        row2.addWidget(self.scope)
        row2.addStretch(1)
        v.addLayout(row2)

        row3 = QHBoxLayout()
        row3.setSpacing(6)
        self.lbl = QLabel('输入关键词后按回车查找')
        self.lbl.setStyleSheet('color:#666;')
        row3.addWidget(self.lbl, 1)
        self.btn_prev = QPushButton('上一个')
        self.btn_next = QPushButton('下一个')
        self.btn_next.setDefault(True)
        self.btn_prev.clicked.connect(lambda: self.step(-1))
        self.btn_next.clicked.connect(lambda: self.step(1))
        row3.addWidget(self.btn_prev)
        row3.addWidget(self.btn_next)
        v.addLayout(row3)

        self.kw.textChanged.connect(self._invalidate)
        self.kw.returnPressed.connect(lambda: self.step(1))
        self.field.currentIndexChanged.connect(self._invalidate)
        self.scope.currentIndexChanged.connect(self._invalidate)
        self.btn_prev.setEnabled(False)
        self.btn_next.setEnabled(False)

    # ---------- 查找 ----------
    def _invalidate(self, *args):
        self._sig = None
        self._hits = []
        self._idx = -1
        kw = self.kw.text().strip()
        if not kw:
            self.lbl.setText('输入关键词后按回车查找')
            self.btn_prev.setEnabled(False)
            self.btn_next.setEnabled(False)
            return
        self._build()
        n = len(self._hits)
        self.lbl.setText('共 %d 个匹配，按回车逐个查看' % n if n else '没有找到「%s」' % kw)
        self.btn_prev.setEnabled(n > 0)
        self.btn_next.setEnabled(n > 0)

    def _sections(self):
        win = self.win
        if self.scope.currentData() == 'cur' and win.current_section is not None:
            return list(win.current_section.iter_self_and_desc())
        return win.project.all_sections()

    def _texts(self, row, key):
        """返回该行参与匹配的 (列key, 文本) 列表。

        V5.1：走统一显示口径——用户在格子里看到的是算出来的结果，
        查找就按结果找，不会出现「明明显示 12 却搜不到」的情况。
        """
        if key == 'all':
            pairs = ['code', 'name', 'part', 'unit', 'formula', 'remark']
            out = [(k, str(cell_display_text(row, k) or '')) for k in pairs]
            for k in (getattr(row, 'custom', None) or {}):
                out.append((k, str(cell_display_text(row, k) or '')))
            return out
        return [(key, str(cell_display_text(row, key) or ''))]

    def _build(self):
        """按当前关键词 / 范围 / 字段重建命中列表。"""
        kw = self.kw.text().strip().lower()
        field = self.field.currentData() or 'all'
        sig = (kw, field, self.scope.currentData())
        if sig == self._sig:
            return
        self._sig = sig
        hits = []
        if kw:
            for sec in self._sections():
                for ri, row in enumerate(sec.rows):
                    for k, text in self._texts(row, field):
                        if kw in (text or '').lower():
                            hits.append((sec, ri, k))
                            break
        self._hits = hits
        self._idx = -1

    def step(self, delta):
        kw = self.kw.text().strip()
        if not kw:
            return
        self._build()
        n = len(self._hits)
        if not n:
            self.lbl.setText('没有找到「%s」' % kw)
            return
        if self._idx < 0:
            self._idx = 0 if delta >= 0 else n - 1
        else:
            self._idx = (self._idx + delta) % n
        sec, ri, key = self._hits[self._idx]
        self.win.goto_cell(sec, ri, key, kw)
        self.lbl.setText('第 %d / %d 个匹配' % (self._idx + 1, n))


class SymbolPicker(QDialog):
    """特殊符号面板：工程符号 + 钢筋等级 + 直径/半径，点一下插入公式框。

    点按钮后插入并保持面板打开，可连续插入；点面板外面自动关闭。
    """

    def __init__(self, insert_cb, parent=None):
        super().__init__(parent)
        self.setWindowFlags(Qt.Popup)
        self.setWindowTitle('特殊符号')
        self.insert_cb = insert_cb
        self.setStyleSheet('''
            QDialog { background:#fbfcfe; border:1px solid #9db4cc; }
            QToolButton { border:1px solid #d8dde3; border-radius:2px; background:#fff;
                          color:#222; font-size:12pt; }
            QToolButton:hover { background:#e8f0fa; border:1px solid #9dbce0; }
            QToolButton:pressed { background:#d4e4f7; }
            QPushButton#symClose { border:1px solid #cfd4da; border-radius:3px;
                          background:#fff; padding:2px 10px; font-size:9pt; }
            QPushButton#symClose:hover { background:#eef3f8; }
        ''')
        lay = QVBoxLayout(self)
        lay.setContentsMargins(8, 6, 8, 6)
        lay.setSpacing(3)

        def title(text):
            lb = QLabel(text)
            lb.setStyleSheet('color:#666;font-size:9pt;')
            lay.addWidget(lb)

        # —— 工程符号 ——
        title('工程符号（插入到公式框光标处）')
        g1 = QGridLayout()
        g1.setContentsMargins(0, 0, 0, 0)
        g1.setSpacing(2)
        for i, (ch, tip) in enumerate(ENG_SYMBOLS):
            b = QToolButton()
            b.setText(ch)
            b.setToolTip(tip)
            b.setFixedSize(34, 28)
            b.clicked.connect(lambda checked=False, c=ch: self.insert_cb(c))
            g1.addWidget(b, i // 9, i % 9)
        lay.addLayout(g1)

        # —— 钢筋等级：TssdEng 字体里的国标制图符号（找不到字体时整组隐藏）——
        fam = tssd_font_family()
        if fam:
            title('钢筋等级（TssdEng 标准制图符号，点击插入公式）')
            g2 = QHBoxLayout()
            g2.setContentsMargins(0, 0, 0, 0)
            g2.setSpacing(3)
            for ch, tip, level, label in TSSD_REBAR_CHARS:
                b = QToolButton()
                b.setText(label)
                b.setToolTip(tip)
                b.setIcon(QIcon(tssd_rebar_pixmap(ch, fam, 34)))
                b.setIconSize(QSizeF(34, 34).toSize())
                b.setToolButtonStyle(Qt.ToolButtonTextUnderIcon)
                b.setFixedSize(56, 62)
                b.clicked.connect(lambda checked=False, c=ch: self.insert_cb(c))
                g2.addWidget(b)
            g2.addStretch(1)
            lay.addLayout(g2)

        row = QHBoxLayout()
        row.addWidget(QLabel('插入位置：公式辅助框光标处，或当前单元格文本末尾'))
        cl = QPushButton('关闭')
        cl.setObjectName('symClose')
        cl.clicked.connect(self.close)
        row.addWidget(cl)
        lay.addLayout(row)


# V5.1：快捷行内置常用函数（显示在「行高自适应」右边）
# (按钮文字, 提示, 插入的模板)
QUICK_FUNCTIONS = [
    ('求和', '求和：SUM(区域)，如 SUM(E2:E9) 逐格相加', 'SUM('),
    ('平均', '求平均：AVERAGE(区域)，如 AVERAGE(E2:E9)', 'AVERAGE('),
    ('最大', '最大值：MAX(区域)，如 MAX(E2:E9)', 'MAX('),
    ('最小', '最小值：MIN(区域)，如 MIN(E2:E9)', 'MIN('),
    ('计数', '计数：COUNT(区域)，统计区域里有内容的格数', 'COUNT('),
    ('中位', '中位数：MEDIAN(区域)', 'MEDIAN('),
]


# 函数面板：分组、显示名、插入模板、插入后光标回退字符数
FUNCTION_GROUPS = [    # V3.7.4：常量组挪到面板最上方（π 在面板左上角，一眼能看到）
    ('常量', [
        ('π', '圆周率', 'π', 0, 'π = 3.14159'),
    ]),
    ('常用运算', [
        ('abs', '绝对值', 'abs()', 1, 'abs(-3) = 3'),
        ('round', '四舍五入', 'round()', 1, 'round(3.456,2) = 3.46'),
        ('ceil', '向上取整', 'ceil()', 1, 'ceil(2.1) = 3'),
        ('floor', '向下取整', 'floor()', 1, 'floor(2.9) = 2'),
        # V3.7.4：幂运算 power 取消（公式里直接写 2^3 即可），改为立方 cube
        ('cube', '立方', 'cube()', 1, 'cube(3) = 27（也可写 3³ 或 3^3）'),
        ('sqr', '平方', 'sqr()', 1, 'sqr(3) = 9'),
        ('sqrt', '开平方', 'sqrt()', 1, 'sqrt(16) = 4（也可写 √16）'),
        ('√', '开方符号', '√()', 1, '√9 = 3、√(3+4)'),
    ]),
    ('三角与角度', [
        ('sin', '正弦', 'sin()', 1, 'sin(radians(30)) = 0.5'),
        ('cos', '余弦', 'cos()', 1, 'cos(0) = 1'),
        ('tan', '正切', 'tan()', 1, 'tan(radians(45)) = 1'),
        ('radians', '角度→弧度', 'radians()', 1, 'radians(180) = 3.1416'),
        ('du', '弧度→角度', 'du()', 1, 'du(3.1416) = 180'),
    ]),
    ('统计', [
        ('max', '最大值', 'max()', 1, 'max(1,2,3) = 3'),
        ('min', '最小值', 'min()', 1, 'min(1,2,3) = 1'),
        ('sum', '求和', 'sum()', 1, 'sum(1,2,3) = 6'),
        ('avg', '求平均值', 'avg()', 1, 'avg(1,2,3) = 2'),
    ]),
    # V3.7.3：台体快捷公式——插入自带[中文说明]注释的模板，按位替换示例数字即可
    ('台体公式', [
        ('frustum4', '四棱台',
         'frustum4(4.8[下底长A],3.6[下底宽B],2.4[上底长a],1.8[上底宽b],1.2[高h])', 0,
         'V=h/6×[AB+(A+a)(B+b)+ab]，括号内按位替换数字，[ ]里是说明可留'),
        ('frustum3', '三棱台',
         'frustum3(6[下边a],5[下边b],4[下边c],3[上边a],2.5[上边b],2[上边c],1.5[高h])', 0,
         'V=h/6×(S下+S上+4×S中)，六个边长自动按海伦公式算面积'),
        ('frustum_c', '圆台',
         'frustum_c(2[下口半径R],1[上口半径r],3[高h])', 0,
         'V=πh/3×(R²+r²+R·r)，已知直径先除以 2 变成半径'),
        ('frustum_ring', '空心圆台',
         'frustum_ring(2[外下R],1.2[外上r],1.5[内下R1],0.7[内上r1],3[高h])', 0,
         'V=外圆台−内圆台（内外同高），按位替换五个半径数字'),
    ]),
]


class FunctionPicker(QDialog):
    """插入函数面板：点函数名即插入“函数名()”，光标停在括号内。"""

    def __init__(self, insert_cb, parent=None):
        super().__init__(parent)
        self.setWindowFlags(Qt.Popup)
        self.setWindowTitle('插入函数')
        self.insert_cb = insert_cb
        self.setStyleSheet('''
            QDialog { background:#fbfcfe; border:1px solid #9db4cc; }
            QToolButton { border:1px solid #d8dde3; border-radius:2px; background:#fff;
                          color:#222; font-size:9pt; text-align:left; padding:3px 6px; }
            QToolButton:hover { background:#e8f0fa; border:1px solid #9dbce0; }
            QToolButton:pressed { background:#d4e4f7; }
            QPushButton#fnClose { border:1px solid #cfd4da; border-radius:3px;
                          background:#fff; padding:2px 10px; font-size:9pt; }
            QPushButton#fnClose:hover { background:#eef3f8; }
        ''')
        lay = QVBoxLayout(self)
        lay.setContentsMargins(8, 6, 8, 6)
        lay.setSpacing(4)

        tip = QLabel('选择函数插入到公式框光标处（括号内输入参数）')
        tip.setStyleSheet('color:#666;font-size:9pt;')
        lay.addWidget(tip)

        for gname, items in FUNCTION_GROUPS:
            lb = QLabel(gname)
            lb.setStyleSheet('color:#24507a;font-size:9pt;font-weight:bold;')
            lay.addWidget(lb)
            grid = QGridLayout()
            grid.setContentsMargins(0, 0, 0, 0)
            grid.setHorizontalSpacing(3)
            grid.setVerticalSpacing(2)
            for i, (name, label, tpl, back, hint) in enumerate(items):
                b = QToolButton()
                b.setText('%s  %s' % (name, label))
                b.setToolTip('%s  ——  %s' % (label, hint))
                b.setFont(QFont('微软雅黑', 9))
                tw = b.fontMetrics().horizontalAdvance(b.text())
                b.setFixedWidth(max(96, tw + 26))
                b.setFixedHeight(26)
                b.clicked.connect(
                    lambda checked=False, t=tpl, k=back: self.insert_cb(t, k))
                grid.addWidget(b, i // 4, i % 4)
            for c in range(4):
                grid.setColumnStretch(c, 1)
            lay.addLayout(grid)

        row = QHBoxLayout()
        note = QLabel('汉字、[] 内的内容为备注不参与计算；Ctrl+Enter 写入单元格')
        note.setStyleSheet('color:#888;font-size:9pt;')
        row.addWidget(note)
        row.addStretch(1)
        cl = QPushButton('关闭')
        cl.setObjectName('fnClose')
        cl.clicked.connect(self.close)
        row.addWidget(cl)
        lay.addLayout(row)


class ProjectInfoDialog(QDialog):
    """工程/项目信息（工程名称、建设单位、施工单位、设计单位、编制日期、备注）。"""

    def __init__(self, project, parent=None, for_new=False):
        super().__init__(parent)
        self.setWindowTitle('新建工程' if for_new else '工程信息设置')
        self.setMinimumWidth(420)
        self.project = project
        self.for_new = for_new
        layout = QFormLayout(self)
        self.edits = {}
        fields = [('proj_name', '工程名称'), ('owner', '建设单位'), ('builder', '施工单位'),
                  ('designer', '设计单位'), ('date', '编制日期'), ('note', '备注')]
        defaults = {'proj_name': project.name, 'date': datetime.date.today().isoformat()}
        for key, label in fields:
            ed = QLineEdit(project.info.get(key, defaults.get(key, '')))
            self.edits[key] = ed
            layout.addRow(label, ed)
        tip = '填写后将写入工程信息，并用于报表表头（工程名称）'
        lbl = QLabel(tip if not for_new else '填写工程信息后创建新工程；只有工程名称必填')
        lbl.setStyleSheet('color:#666;')
        lbl.setWordWrap(True)
        layout.addRow(lbl)
        if for_new:
            self.edits['proj_name'].selectAll()
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText('确定')
        bb.button(QDialogButtonBox.Cancel).setText('取消')
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        layout.addWidget(bb)

    def apply(self):
        self.project.name = self.edits['proj_name'].text().strip() or self.project.name
        for k, ed in self.edits.items():
            self.project.info[k] = ed.text().strip()


class ReportSettingsDialog(QDialog):
    """页面设置：表头标题、页眉页脚、上下左右页边距、纸张方向、水平/垂直对齐。"""

    def __init__(self, report, parent=None):
        super().__init__(parent)
        self.setWindowTitle('页面设置（打印 / 导出）')
        self.setMinimumWidth(560)
        self.report = dict(report)
        form = QFormLayout(self)
        self.ed_title = QLineEdit(self.report.get('title', ''))
        self.ed_title.setPlaceholderText('留空则使用"工程名 工程量计算书"')
        self.ed_header = QLineEdit(self.report.get('header', ''))
        self.ed_header.setPlaceholderText('每页顶部文字，如：XX项目 造价咨询有限公司')
        self.ed_footer_left = QLineEdit(self.report.get('footer_left', ''))
        self.ed_footer_left.setPlaceholderText('例如：编制人：__________')
        self.ed_footer_center = QLineEdit(self.report.get('footer_center', ''))
        self.ed_footer_center.setPlaceholderText('中间文字（页码自动加在后面）')
        self.ed_footer_right = QLineEdit(self.report.get('footer_right', ''))
        self.ed_footer_right.setPlaceholderText('例如：复核人：__________')
        if not (self.ed_footer_left.text() or self.ed_footer_center.text()
                or self.ed_footer_right.text()):
            # 兼容旧版单一页脚字段
            self.ed_footer_center.setText(self.report.get('footer', ''))
        form.addRow('表头标题：', self.ed_title)
        form.addRow('页眉：', self.ed_header)
        form.addRow('页脚左：', self.ed_footer_left)
        form.addRow('页脚中：', self.ed_footer_center)
        form.addRow('页脚右：', self.ed_footer_right)

        # —— 页脚字体（V3.7.11：页脚/页码字号可自定义，默认与计算书字号一致）——
        self.cb_footer_font = QFontComboBox()
        self._footer_font_req = str(self.report.get('footer_font') or '微软雅黑')
        try:
            if self._footer_font_req in QFontDatabase().families():
                self.cb_footer_font.setCurrentFont(QFont(self._footer_font_req))
        except Exception:
            pass
        self.cb_footer_font.setMaximumWidth(240)
        form.addRow('页脚字体：', self.cb_footer_font)
        self.sp_footer_size = QDoubleSpinBox()
        self.sp_footer_size.setRange(5.0, 40.0)
        self.sp_footer_size.setDecimals(1)
        self.sp_footer_size.setSingleStep(0.5)
        self.sp_footer_size.setSuffix(' pt')
        try:
            _fsz = float(self.report.get('footer_font_size') or 9.0)
        except (TypeError, ValueError):
            _fsz = 9.0
        self.sp_footer_size.setValue(_fsz)
        self.sp_footer_size.setToolTip('页脚与页码的字号；默认 9pt，与计算书表格字号一致。')
        form.addRow('页脚字号：', self.sp_footer_size)

        # —— 打印页码范围（V3.7.11：系统打印框的页码范围之前不生效，这里再加一层）——
        self.cb_prange = QComboBox()
        self.cb_prange.addItem('全部页', 'all')
        self.cb_prange.addItem('指定起止页', 'custom')
        try:
            _pf = int(self.report.get('print_from') or 0)
            _pt = int(self.report.get('print_to') or 0)
        except (TypeError, ValueError):
            _pf = _pt = 0
        self.cb_prange.setCurrentIndex(1 if (_pf > 0 or _pt > 0) else 0)
        form.addRow('打印页码范围：', self.cb_prange)
        prange_box = QWidget()
        pg = QHBoxLayout(prange_box)
        pg.setContentsMargins(0, 0, 0, 0)
        self.sp_pfrom = QSpinBox()
        self.sp_pfrom.setRange(1, 9999)
        self.sp_pfrom.setValue(max(1, _pf or 1))
        self.sp_pto = QSpinBox()
        self.sp_pto.setRange(1, 9999)
        self.sp_pto.setValue(max(1, _pt or 1))
        pg.addWidget(QLabel('第'))
        pg.addWidget(self.sp_pfrom)
        pg.addWidget(QLabel('页 至 第'))
        pg.addWidget(self.sp_pto)
        pg.addWidget(QLabel('页'))
        pg.addStretch(1)
        self.sp_pfrom.setEnabled(self.cb_prange.currentData() == 'custom')
        self.sp_pto.setEnabled(self.cb_prange.currentData() == 'custom')
        self.cb_prange.currentIndexChanged.connect(
            lambda _i: (self.sp_pfrom.setEnabled(self.cb_prange.currentData() == 'custom'),
                        self.sp_pto.setEnabled(self.cb_prange.currentData() == 'custom')))
        form.addRow('', prange_box)
        tip_prange = QLabel('提示：系统打印窗口里的「页码范围」同样有效，并且会'
                            '预填到这里；两处不一致时以系统打印窗口的选择为准。'
                            '选「全部页」即打印整本计算书。')
        tip_prange.setStyleSheet('color:#777;font-size:9pt;')
        tip_prange.setWordWrap(True)
        form.addRow('', tip_prange)

        # —— 页边距：上下左右分别设置 ——
        margins = self.report.get('margins') or {}
        base = float(margins.get('left', self.report.get('margin', 1.9)))
        self.sp_top = self._spin(margins.get('top', base))
        self.sp_bottom = self._spin(margins.get('bottom', base))
        self.sp_left = self._spin(margins.get('left', base))
        self.sp_right = self._spin(margins.get('right', base))
        margin_box = QWidget()
        mg = QHBoxLayout(margin_box)
        mg.setContentsMargins(0, 0, 0, 0)
        for text, sp in (('上', self.sp_top), ('下', self.sp_bottom),
                         ('左', self.sp_left), ('右', self.sp_right)):
            mg.addWidget(QLabel(text))
            mg.addWidget(sp)
        form.addRow('页边距(cm)：', margin_box)

        self.cb_orient = QComboBox()
        self.cb_orient.addItems(['纵向', '横向'])
        self.cb_orient.setCurrentText('横向' if self.report.get('orientation') == 'landscape' else '纵向')
        form.addRow('纸张方向：', self.cb_orient)

        # —— 纸张大小：取系统打印机支持的纸张，也可自定义宽高 ——
        paper = paper_of(self.report)
        self.cb_paper = QComboBox()
        self._papers = system_paper_list()
        for name, w, h in self._papers:
            self.cb_paper.addItem('%s（%0.0f×%0.0f mm）' % (name, w, h), (name, w, h))
        self.cb_paper.addItem('自定义', None)
        self.sp_pw = QDoubleSpinBox()
        self.sp_ph = QDoubleSpinBox()
        for sp, val in ((self.sp_pw, paper['w']), (self.sp_ph, paper['h'])):
            sp.setRange(50.0, 2000.0)
            sp.setDecimals(1)
            sp.setSingleStep(1.0)
            sp.setSuffix(' mm')
            sp.setValue(val)
        paper_row = QHBoxLayout()
        paper_row.setContentsMargins(0, 0, 0, 0)
        paper_row.addWidget(self.cb_paper, 2)
        paper_row.addWidget(QLabel('宽'))
        paper_row.addWidget(self.sp_pw)
        paper_row.addWidget(QLabel('高'))
        paper_row.addWidget(self.sp_ph)
        form.addRow('纸张大小：', paper_row)
        # 选中与当前尺寸匹配的纸张
        idx = self.cb_paper.count() - 1
        for i, (_n, w, h) in enumerate(self._papers):
            if abs(w - paper['w']) < 0.6 and abs(h - paper['h']) < 0.6:
                idx = i
                break
        self.cb_paper.setCurrentIndex(idx)
        self._on_paper_changed()
        self.cb_paper.currentIndexChanged.connect(self._on_paper_changed)

        self.cb_halign = QComboBox()
        for text, val in (('居中', 'center'), ('靠左', 'left'), ('靠右', 'right')):
            self.cb_halign.addItem(text, val)
        self.cb_halign.setCurrentIndex(max(0, self.cb_halign.findData(self.report.get('halign', 'left'))))
        form.addRow('水平对齐：', self.cb_halign)
        self.cb_valign = QComboBox()
        for text, val in (('居中', 'center'), ('置顶', 'top'), ('置底', 'bottom')):
            self.cb_valign.addItem(text, val)
        self.cb_valign.setCurrentIndex(max(0, self.cb_valign.findData(self.report.get('valign', 'center'))))
        form.addRow('垂直对齐：', self.cb_valign)

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText('确定')
        bb.button(QDialogButtonBox.Cancel).setText('取消')
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        form.addRow(bb)

    @staticmethod
    def _spin(value):
        sp = QDoubleSpinBox()
        sp.setRange(0.0, 10.0)
        sp.setSingleStep(0.1)
        sp.setDecimals(1)
        sp.setSuffix(' cm')
        sp.setValue(float(value))
        return sp

    def _on_paper_changed(self, *args):
        """选了预设纸张 → 宽高跟着变且锁定；选“自定义” → 可自由输入。"""
        data = self.cb_paper.currentData()
        custom = data is None
        self.sp_pw.setEnabled(custom)
        self.sp_ph.setEnabled(custom)
        if not custom:
            _name, w, h = data
            self.sp_pw.setValue(w)
            self.sp_ph.setValue(h)

    def current_paper(self):
        data = self.cb_paper.currentData()
        if data is None:
            return {'name': '自定义', 'w': round(self.sp_pw.value(), 1),
                    'h': round(self.sp_ph.value(), 1)}
        return {'name': data[0], 'w': float(data[1]), 'h': float(data[2])}

    def _footer_font_name(self):
        """页脚字体名。

        本机字库里没有这个字体时 QFontComboBox 会回退到别的字体，
        这时要保留原来的名字（打印时 Qt 会自动替换显示）。
        """
        try:
            if self._footer_font_req in QFontDatabase().families():
                return self.cb_footer_font.currentFont().family()
        except Exception:
            pass
        return self._footer_font_req

    def apply(self):
        paper = self.current_paper()
        orient = 'landscape' if self.cb_orient.currentText() == '横向' else 'portrait'
        # 换纸张/方向后若页边距超出可用区域，自动收进合理范围
        pw, ph = paper['w'], paper['h']
        if orient == 'landscape':
            pw, ph = ph, pw
        max_lr = max(0.5, pw / 10.0 - 5.0)
        max_tb = max(0.5, ph / 10.0 - 5.0)
        self.report.update({
            'title': self.ed_title.text().strip(),
            'header': self.ed_header.text().strip(),
            'footer_left': self.ed_footer_left.text().strip(),
            'footer_center': self.ed_footer_center.text().strip(),
            'footer_right': self.ed_footer_right.text().strip(),
            'footer_font': self._footer_font_name(),
            'footer_font_size': float(self.sp_footer_size.value()),
            'print_from': (int(self.sp_pfrom.value())
                           if self.cb_prange.currentData() == 'custom' else 0),
            'print_to': (int(self.sp_pto.value())
                         if self.cb_prange.currentData() == 'custom' else 0),
            'margins': {
                'top': min(self.sp_top.value(), max_tb),
                'bottom': min(self.sp_bottom.value(), max_tb),
                'left': min(self.sp_left.value(), max_lr),
                'right': min(self.sp_right.value(), max_lr),
            },
            'margin': self.sp_left.value(),   # 兼容旧字段
            'orientation': orient,
            'paper': paper,
            'halign': self.cb_halign.currentData() or 'left',
            'valign': self.cb_valign.currentData() or 'center',
        })


class FillColorDialog(QDialog):
    """行/列/单元格填充颜色：选颜色 + 选范围（整行 / 整列 / 仅当前单元格）。"""

    PALETTE = [
        ('#FFF2CC', '浅黄'), ('#FFE699', '黄'), ('#FFD966', '金黄'), ('#FFC000', '橙黄'),
        ('#F4B183', '橙'), ('#F8CBAD', '浅橙红'), ('#FF9999', '红'), ('#FF7C80', '深红'),
        ('#E2EFDA', '浅绿'), ('#C6E0B4', '绿'), ('#A9D08E', '深绿'), ('#70AD47', '草绿'),
        ('#DDEBF7', '浅蓝'), ('#BDD7EE', '蓝'), ('#9DC3E6', '中蓝'), ('#B4C6E7', '灰蓝'),
        ('#E4DFEC', '浅紫'), ('#D9D2E9', '紫'), ('#DAEEF3', '青'), ('#F2F2F2', '浅灰'),
        ('#E7E6E6', '灰'), ('#D0CECE', '中灰'), ('#D6DCE4', '灰蓝2'), ('#FFFFFF', '白色'),
    ]

    def __init__(self, parent=None, scope='cell', color=''):
        super().__init__(parent)
        self.setWindowTitle('填充颜色')
        self.setMinimumWidth(430)
        self.color = color or ''
        self.scope = scope
        lay = QVBoxLayout(self)
        lay.setContentsMargins(12, 10, 12, 10)
        lay.setSpacing(6)

        tip = QLabel('选择颜色后点“确定”应用到选中的区域；点“清除填充”去掉颜色。')
        tip.setStyleSheet('color:#666;font-size:9pt;')
        lay.addWidget(tip)

        # 应用范围
        scope_row = QHBoxLayout()
        scope_row.addWidget(QLabel('应用范围：'))
        self.scope_group = QButtonGroup(self)
        for i, (text, val) in enumerate((('整行', 'row'), ('整列', 'col'), ('仅选中单元格', 'cell'))):
            rb = QRadioButton(text)
            rb.setProperty('scope', val)
            if val == self.scope:
                rb.setChecked(True)
            self.scope_group.addButton(rb, i)
            scope_row.addWidget(rb)
        scope_row.addStretch(1)
        lay.addLayout(scope_row)

        # 色板
        grid = QGridLayout()
        grid.setSpacing(3)
        self._btns = []
        for i, (hexv, name) in enumerate(self.PALETTE):
            b = QToolButton()
            b.setFixedSize(44, 26)
            b.setToolTip(name)
            b.setStyleSheet('QToolButton { background:%s; border:1px solid #b6bcc4; }'
                            'QToolButton:hover { border:2px solid #2f5597; }' % hexv)
            b.clicked.connect(lambda checked=False, c=hexv: self._pick(c))
            grid.addWidget(b, i // 8, i % 8)
            self._btns.append((b, hexv))
        lay.addLayout(grid)

        # 当前颜色 + 自定义
        cur_row = QHBoxLayout()
        cur_row.addWidget(QLabel('当前颜色：'))
        self.lbl_cur = QLabel()
        self.lbl_cur.setFixedSize(56, 24)
        self.lbl_cur.setStyleSheet('border:1px solid #b6bcc4; background:%s;'
                                   % (self.color or '#ffffff'))
        cur_row.addWidget(self.lbl_cur)
        self.lbl_hex = QLabel(self.color or '无填充')
        self.lbl_hex.setStyleSheet('color:#555;font-size:9pt;')
        cur_row.addWidget(self.lbl_hex)
        btn_custom = QPushButton('自定义颜色…')
        btn_custom.clicked.connect(self._custom)
        cur_row.addWidget(btn_custom)
        cur_row.addStretch(1)
        lay.addLayout(cur_row)
        self._highlight_current()

        bb = QHBoxLayout()
        btn_clear = QPushButton('清除填充')
        btn_clear.clicked.connect(self._clear)
        bb.addWidget(btn_clear)
        bb.addStretch(1)
        box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        box.button(QDialogButtonBox.Ok).setText('确定')
        box.button(QDialogButtonBox.Cancel).setText('取消')
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        bb.addWidget(box)
        lay.addLayout(bb)

    def _pick(self, hexv):
        self.color = hexv
        self.lbl_cur.setStyleSheet('border:1px solid #b6bcc4; background:%s;' % hexv)
        self.lbl_hex.setText(hexv.upper())
        self._highlight_current()

    def _highlight_current(self):
        for b, hexv in self._btns:
            base = 'QToolButton { background:%s; border:1px solid #b6bcc4; }' % hexv
            if hexv.lower() == (self.color or '').lower():
                b.setStyleSheet('QToolButton { background:%s; border:2px solid #2f5597; }' % hexv)
            else:
                b.setStyleSheet(base + 'QToolButton:hover { border:2px solid #2f5597; }')

    def _custom(self):
        c = QColorDialog.getColor(QColor(self.color or '#FFF2CC'), self, '选择填充颜色')
        if c.isValid():
            self._pick(c.name())

    def _clear(self):
        self.color = ''
        self.lbl_cur.setStyleSheet('border:1px solid #b6bcc4; background:#ffffff;')
        self.lbl_hex.setText('无填充')
        self._highlight_current()
        self.accept()

    def current_scope(self):
        for rb in self.scope_group.buttons():
            if rb.isChecked():
                return rb.property('scope')
        return 'cell'


class MainWindow(QMainWindow):
    # 去掉 Windows 系统标题栏，改用自绘标题栏（信息块放在真正的窗口右上角）
    FRAMELESS = True
    RESIZE_MARGIN = 6          # 边缘拖拽调整大小的感应宽度（px）

    def __init__(self, app):
        super().__init__()
        self.app = app
        # 自绘标题栏相关状态
        self._maximized = False
        self._normal_geom = None
        self._rs_dir = ''          # 正在拖拽的边：l/r/t/b 组合
        self._rs_gpos = None
        self._rs_geom = None
        self._cursor_overridden = False
        if self.FRAMELESS:
            self.setWindowFlag(Qt.FramelessWindowHint, True)
            try:
                app.installEventFilter(self)
            except Exception:
                pass
        self.settings = make_settings()
        self.precision = int(self.settings.value('precision', 3))
        # V3.7.0：选项配置（项目选项 / 选项配置 两个对话框读写的就是这份配置）
        self.options = self._load_options()
        self.annotation_labels = self._load_json('annotation_labels', [])
        self.custom_symbols = self._load_json('custom_symbols', [])
        self.project = Project('未命名工程')
        self.current_section = self.project.root
        # V3.7.4：启动的空白工程也预置默认空行，表格一打开就有可输入区
        self._apply_default_rows(self.project.root)
        self.current_file = None
        self.recent = self.settings.value('recent', [], type=list) or []
        self._loading = False
        self._auto_sizing = False   # 程序自动改列宽时不切换到手动模式
        self._formula_row = None   # 辅助框当前关联的行索引
        self._formula_col = None   # V3.9：辅助框当前关联的列（工程量列固定 A，其余 B、C…）
        self._print_area = None    # 选定打印区域：{'section', 'rows', 'keys'}
        self._syncing = False      # 双向同步防循环标志
        self._cell_editor = None   # 当前正在编辑的表格单元格编辑器
        self._ref_anchor = ''      # WPS 式点选引用：区间起点地址
        # 自动保存设置
        self.autosave_enabled = self.settings.value('autosave_enabled', False, type=bool)
        self.autosave_min = int(self.settings.value('autosave_min', 5))
        # V3.6.1：备份默认放到固定目录 D:\手算工程量计算书\bak，不再跟随工程文件目录。
        # 老设置里存的是工程目录（或空）时，用一次性标记迁移到默认目录；
        # 之后用户在「选项配置」里手动指定的目录原样保留。
        if self.settings.value('backup_dir_v361', '', type=str) != '1':
            self.autosave_dir = DEFAULT_BACKUP_DIR
            self.settings.setValue('autosave_dir', self.autosave_dir)
            self.settings.setValue('backup_dir_v361', '1')
        else:
            self.autosave_dir = (self.settings.value('autosave_dir', DEFAULT_BACKUP_DIR, type=str)
                                 or DEFAULT_BACKUP_DIR)
        self._dirty = False
        # 行高默认自适应；V3.6.0 起列宽默认使用列定义里的固定宽度，
        # 新增列/刷新表格不会再把用户调好的列宽全部打乱。
        self._row_autofit = self.settings.value('row_autofit', True, type=bool)
        if self.settings.value('width_mode_v36', '', type=str) != 'fixed':
            self._col_autofit = False
            self.settings.setValue('width_mode_v36', 'fixed')
            self.settings.setValue('col_autofit', False)
        else:
            self._col_autofit = self.settings.value('col_autofit', False, type=bool)
        # 当前行 / 列高亮（只加淡色底纹，不改变选择模式，避免影响框选删除、粘贴锚点）
        self._hilite_row = self.settings.value('hilite_row', False, type=bool)
        # V2.10.0：格式刷拾取的格式、生效中的筛选条件
        self._paint_fmt = None
        self._filter = None
        self._hilite_col = self.settings.value('hilite_col', False, type=bool)
        # 表格字体（类型取系统字库，大小 6-24；空 = 跟随软件默认微软雅黑）
        self._font_family = self.settings.value('table_font_family', '') or ''
        self._font_size = int(self.settings.value('table_font_size', 0) or 0)
        # 撤销 / 恢复：栈里存的是“改动前”的工程快照
        self._undo_stack = []        # [(标签, 快照)]
        self._redo_stack = []
        self._pending_undo = None    # 正在连续编辑时的改动前快照
        self._pending_label = ''
        self.last_file = self.settings.value('last_file', '') or ''
        self._clip_section = None     # 项目结构树里复制出来的节点（待粘贴）
        self._summary_dialog = None   # 分类汇总弹窗
        self.autosave_timer = QTimer(self)
        self.autosave_timer.timeout.connect(self.autosave_tick)
        self.reset_autosave_timer()

        self.update_title()
        self.resize(1500, 900)
        self.setMinimumWidth(1100)
        # V3.7.0：快速启动 → 记住上次关闭窗口大小及位置
        if self.opt('save_geometry', True) and not os.environ.get('CALCBOOK_NO_RESTORE'):
            geo = self.settings.value('win_geometry')
            if geo:
                try:
                    self.restoreGeometry(geo)
                except Exception:
                    pass
        def res_path(name):
            base = getattr(sys, '_MEIPASS', HERE)
            return os.path.join(base, name)
        icon = res_path('calcbook.ico')
        if not os.path.exists(icon):
            icon = res_path('rabbit-green.ico')
        self.app_icon_path = icon
        if os.path.exists(icon):
            self.setWindowIcon(QIcon(icon))
            app.setWindowIcon(QIcon(icon))
        # 打包运行时自动维护 .gcls 关联（换过目录/首次运行都会重新指向当前 exe）
        if getattr(sys, 'frozen', False) and assoc_needs_update():
            register_file_assoc()
        self.build_ui()
        self._apply_table_font(refit=False)   # 恢复上次设置的表格字体
        # V3.4：不再默认打开用户上次工程（隐私 + 防止正在编辑时更新程序导致丢数据）。
        # 每次启动都显示全新空白工程；只有显式设置 CALCBOOK_RESTORE=1 才恢复
        # （双击 .gcls 文件打开由 main() 的命令行参数单独处理，不受此影响）。
        restored = False
        if os.environ.get('CALCBOOK_RESTORE') == '1' or self.opt('autoload_last', False):
            restored = self.restore_last_project()
        if not restored:
            self.refresh_tree()
            self.refresh_table()
        # 避免把上次工程路径留在配置里：默认清空自动恢复目标（最近打开列表另存）
        if self.last_file and not restored and not self.opt('autoload_last', False):
            self.last_file = ''
            try:
                self.settings.remove('last_file')
            except Exception:
                pass
        self.update_recent_menu()
        # 诊断开关（发版时用 set CALCBOOK_DUMP=1 启动，会把面板几何写到 dump 文件）
        if os.environ.get('CALCBOOK_DUMP'):
            QTimer.singleShot(3000, self._dump_geometry)
        # V5.2：启动后延时静默检查一次更新（网络不通就静默失败，不打扰用户）
        QTimer.singleShot(8000, self._auto_check_update)

    # ---------------- 选项配置读写（V3.7.0）----------------
    def _load_json(self, key, default):
        """从设置里读一段 JSON（设置文件被改坏时返回默认值，不影响启动）。"""
        raw = self.settings.value(key, '', type=str)
        if not raw:
            return list(default)
        try:
            data = json.loads(raw)
        except Exception:
            return list(default)
        return data if isinstance(data, type(default)) else list(default)

    def _save_json(self, key, value):
        try:
            self.settings.setValue(key, json.dumps(value, ensure_ascii=False))
        except Exception:
            pass

    def _load_options(self):
        """读取「选项配置」的全部设置。"""
        raw = self.settings.value('options_json', '', type=str)
        data = {}
        if raw:
            try:
                data = json.loads(raw)
            except Exception:
                data = {}
        opt = merged_options(data if isinstance(data, dict) else {})
        # 老版本把字号存在 table_font_size 里，这里迁移一次到“显示配置 → 字体大小”
        if isinstance(data, dict) and 'font_size' not in data:
            try:
                legacy = int(self.settings.value('table_font_size', 0) or 0)
                if legacy > 0:
                    opt['font_size'] = max(7, min(20, legacy))
            except Exception:
                pass
        # 自动保存的三个值历史上是独立存的，这里合并进来，保证两处一致
        opt['autosave_enabled'] = bool(self.settings.value('autosave_enabled', False, type=bool))
        opt['autosave_min'] = int(self.settings.value('autosave_min', 5) or 5)
        # V3.7.4：默认计算式个数 1 → 15 的一次性迁移——只迁移“还是老默认值 1”的设置，
        # 用户自己改成过别的值（0 或 ≥2）不动
        try:
            if int(opt.get('default_rows', 1) or 0) == 1 \
                    and not self.settings.value('default_rows_v374', False, type=bool):
                opt['default_rows'] = 15
                self.settings.setValue('default_rows_v374', True)
                if isinstance(data, dict):
                    data['default_rows'] = 15
                    self.settings.setValue('options_json', json.dumps(data, ensure_ascii=False))
        except Exception:
            pass
        opt['autosave_dir'] = self.settings.value('autosave_dir', '', type=str) or ''
        return opt

    def save_options(self, opt=None):
        """保存选项，并立即同步到各生效点（字体、自动保存、备份目录等）。"""
        if opt is not None:
            self.options = merged_options(opt)
        else:
            self.options = merged_options(self.options)
        self._save_json('options_json', self.options)
        # 自动保存相关的三项仍按老方式单独存一份，老工程/老脚本不受影响
        self.autosave_enabled = bool(self.options.get('autosave_enabled', False))
        self.autosave_min = int(self.options.get('autosave_min', 3) or 3)
        self.autosave_dir = self.options.get('autosave_dir', '') or ''
        self.settings.setValue('autosave_enabled', self.autosave_enabled)
        self.settings.setValue('autosave_min', self.autosave_min)
        self.settings.setValue('autosave_dir', self.autosave_dir)
        self.reset_autosave_timer()
        self.apply_option_effects()

    def opt(self, key, default=None):
        """取一项选项。"""
        if key in self.options:
            return self.options[key]
        return DEFAULT_OPTIONS.get(key, default)

    def apply_option_effects(self):
        """把选项立刻作用到界面（字体大小、辅助窗、ribbon 展开等）。"""
        try:
            family = getattr(self, '_font_family', '') or '微软雅黑'
            size = int(self.opt('font_size', 9) or 9)
            self._apply_table_font(family, size, refit=True)
        except Exception:
            pass
        try:
            self.set_helper_visible(bool(self.opt('show_helper', True)))
        except Exception:
            pass
        try:
            self.set_ribbon_expanded(bool(self.opt('ribbon_expanded', True)))
        except Exception:
            pass
        try:
            table = getattr(self, 'table', None)
            if table is not None:
                table.enter_dir = self.opt('enter_dir', 'down')
        except Exception:
            pass
        try:
            self.apply_note_color()
        except Exception:
            pass
        try:
            self.refresh_tree()
        except Exception:
            pass

    def _dump_geometry(self):
        try:
            p = os.path.join(os.path.expanduser('~'), 'calcbook_dump.txt')
            with open(p, 'w', encoding='utf-8') as f:
                f.write('win %dx%d\n' % (self.width(), self.height()))
                f.write('main sizes %s width %s\n' % (self.main_split.sizes(), self.main_split.width()))
                f.write('left %s sum %s work %s\n' % (
                    self.left_frame.width(), self.summary_panel.width(), self.work_pane.width()))
                f.write('left_split %s h %s\n' % (self.left_split.sizes(), self.left_split.height()))
                f.write('const %s\n' % self.const_box.height())
                f.write('folded nav=%s sum=%s const=%s\n' % (
                    self._nav_folded, self._sum_folded, self._const_folded))
                f.write('const rows %s cols %s\n' % (
                    self.const_list.rowCount(),
                    [self.const_list.columnWidth(i) for i in range(3)]))
                f.write('summary rows %s\n' % self.summary_panel.table.rowCount())
                f.write('section %s level %s rows %d table %d\n' % (
                    self.current_section.name, self.project.level_of(self.current_section),
                    len(self.current_section.rows), self.table.rowCount()))
                f.write('autofit col=%s row=%s\n' % (self._col_autofit, self._row_autofit))
        except Exception as e:
            pass

    # ---------------- 标题栏 / 上次工程 ----------------
    def update_title(self):
        """自绘标题栏：左上角放“软件图标 + 软件名版本 + 工程文件名称 + 文件位置”，
        工程名（“某某项目”）只留在窗口标题（任务栏）里。"""
        name = (self.project.name or '').strip() or '未命名工程'
        self.setWindowTitle(name)
        try:
            if hasattr(self, 'title_strip'):
                self.title_strip.set_project_name(name)
        except Exception:
            pass
        self.update_file_info()

    def update_file_info(self):
        """把“软件图标 + 软件名 版本 | 工程文件名称 | [文件存放详细地址]”刷到标题栏左端。"""
        if not hasattr(self, 'title_strip'):
            return
        path = getattr(self, 'current_file', '') or ''
        try:
            fname = os.path.basename(os.path.normpath(path)) if path else ''
        except Exception:
            fname = ''
        try:
            self.title_strip.set_file_info(f'{APP_NAME} V{APP_VER}', path, fname)
        except Exception:
            pass

    # ---------------- 自绘标题栏：窗口控制 + 边缘缩放 ----------------
    def _ensure_taskbar_entry(self):
        """自绘标题栏（无边框）默认不会出现在任务栏，补上 WS_EX_APPWINDOW。"""
        try:
            if not self.FRAMELESS:
                return
            hwnd = ctypes.c_void_p(int(self.winId()))
            GWL_EXSTYLE = -20
            WS_EX_APPWINDOW = 0x00040000
            user32 = ctypes.windll.user32
            user32.GetWindowLongW.argtypes = [ctypes.c_void_p, ctypes.c_int]
            user32.GetWindowLongW.restype = ctypes.c_long
            user32.SetWindowLongW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_long]
            user32.SetWindowLongW.restype = ctypes.c_long
            ex = user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
            if not (ex & WS_EX_APPWINDOW):
                user32.SetWindowLongW(hwnd, GWL_EXSTYLE, ex | WS_EX_APPWINDOW)
        except Exception:
            pass

    def _work_area(self):
        """当前屏幕的可用区域（去掉任务栏）。"""
        try:
            scr = self.screen() or QApplication.primaryScreen()
            return scr.availableGeometry()
        except Exception:
            return QRect(0, 0, 1500, 900)

    def toggle_maximize(self):
        """最大化 / 还原（自绘标题栏没有系统按钮，只能自己实现）。"""
        try:
            if self._maximized:
                if self._normal_geom is not None:
                    self.setGeometry(self._normal_geom)
                self._maximized = False
            else:
                self._normal_geom = QRect(self.geometry())
                self.setGeometry(self._work_area())
                self._maximized = True
            try:
                self.title_strip.set_maximized(self._maximized)
            except Exception:
                pass
        except Exception:
            pass

    def _win_minimize(self):
        try:
            self.showMinimized()
        except Exception:
            pass

    def _win_close(self):
        try:
            self.close()
        except Exception:
            pass

    def _hit_edge(self, gpos):
        """判断鼠标是否在窗口边缘，返回方向串（l/r/t/b 组合），不在边缘返回空串。"""
        try:
            r = self.frameGeometry()
            m = self.RESIZE_MARGIN
            x, y = gpos.x(), gpos.y()
            left = abs(x - r.left()) <= m
            right = abs(x - r.right()) <= m
            top = abs(y - r.top()) <= m
            bottom = abs(y - r.bottom()) <= m
            if not (left or right or top or bottom):
                return ''
            if top and left:
                return 'tl'
            if top and right:
                return 'tr'
            if bottom and left:
                return 'bl'
            if bottom and right:
                return 'br'
            if left:
                return 'l'
            if right:
                return 'r'
            if top:
                return 't'
            return 'b'
        except Exception:
            return ''

    _EDGE_CURSORS = {
        'l': Qt.SizeHorCursor, 'r': Qt.SizeHorCursor,
        't': Qt.SizeVerCursor, 'b': Qt.SizeVerCursor,
        'tl': Qt.SizeFDiagCursor, 'br': Qt.SizeFDiagCursor,
        'tr': Qt.SizeBDiagCursor, 'bl': Qt.SizeBDiagCursor,
    }

    def _set_edge_cursor(self, direction):
        """边缘显示调整大小的鼠标指针。"""
        try:
            if direction:
                if not self._cursor_overridden:
                    QApplication.setOverrideCursor(QCursor(self._EDGE_CURSORS.get(direction, Qt.ArrowCursor)))
                    self._cursor_overridden = True
            elif self._cursor_overridden:
                QApplication.restoreOverrideCursor()
                self._cursor_overridden = False
        except Exception:
            pass

    def _apply_resize(self, gpos):
        """按鼠标位移调整窗口大小。"""
        try:
            g = QRect(self._rs_geom)
            dx = gpos.x() - self._rs_gpos.x()
            dy = gpos.y() - self._rs_gpos.y()
            d = self._rs_dir
            if 'l' in d:
                if g.width() - dx >= self.minimumWidth():
                    g.setLeft(g.left() + dx)
            if 'r' in d:
                g.setRight(g.right() + dx)
            if 't' in d:
                if g.height() - dy >= self.minimumHeight():
                    g.setTop(g.top() + dy)
            if 'b' in d:
                g.setBottom(g.bottom() + dy)
            self.setGeometry(g)
        except Exception:
            pass

    def eventFilter(self, obj, ev):
        """应用级事件过滤：窗口边缘的拖拽缩放 + 指针形状。"""
        try:
            # 冻结窗格：主表视口尺寸变化 → 重摆镜像（V3.2）
            if (getattr(self, 'frozen', None) is not None
                    and hasattr(self, 'table') and obj is self.table.viewport()
                    and ev.type() == QEvent.Resize):
                self.frozen.update_geometry()

            # 独立弹窗（单位下拉框、菜单、提示气泡等）不能参与主窗口的边缘缩放：
            # 弹窗是独立顶层窗口，其选项若恰好落在主窗口边缘 6px 内，点击会被
            # 下面的边缘检测 return True 吃掉，表现为“下拉选项点不中”。
            # 主窗口自身及其子控件（标题栏等）的 window() 就是 self，照常处理。
            if isinstance(obj, QWidget):
                top = obj.window()
                if top is not None and top is not self:
                    return False
            et = ev.type()
            # V3.5.0：Ctrl + 鼠标滚轮缩放表格（WPS 式），先于窗口边缘/普通滚动处理
            if (et == QEvent.Wheel and (ev.modifiers() & Qt.ControlModifier)
                    and self._is_table_wheel_target(obj)):
                dy = ev.angleDelta().y() or ev.pixelDelta().y()
                if dy:
                    self.zoom_table(1 if dy > 0 else -1)
                return True
            # 双击单元格进入编辑态后，Ctrl+V 事件被单元格编辑器（QLineEdit）消费，
            # 到不了表格的 keyPressEvent，于是多行数据只塞进当前单元格、行数也不会
            # 自动扩展。这里接管：若焦点在表格编辑器里且剪贴板是多行/多列(TSV)，
            # 先关掉编辑器再走自定义粘贴，由 paste_text 负责自动加行。
            if (et == QEvent.KeyPress and ev.key() == Qt.Key_V
                    and (ev.modifiers() & Qt.ControlModifier)
                    and isinstance(obj, QLineEdit)):
                p = obj
                in_table = False
                while p is not None:
                    if p is self.table:
                        in_table = True
                        break
                    p = p.parent()
                if in_table:
                    clip = QApplication.clipboard().text()
                    if clip and ('\n' in clip or '\r' in clip or '\t' in clip):
                        try:
                            self.table.closeEditor(obj, QAbstractItemDelegate.NoHint)
                        except Exception:
                            pass
                        self.paste_text(clip)
                        return True
            # V3.9.1：WPS 式点选引用——正在编辑公式格时点击其它单元格，
            # 把它的地址插到光标处（Shift+点击生成区间），而不是挪走选中格。
            if (et == QEvent.MouseButtonPress and ev.button() == Qt.LeftButton
                    and hasattr(self, 'table') and obj is self.table.viewport()
                    and getattr(self, '_cell_editor', None) is not None):
                try:
                    ed = self._cell_editor
                    hit = self.table.indexAt(ev.pos())
                    if hit.isValid():
                        letter = self.calc_letters().get(
                            self.col_key(hit.column()), '')
                        if letter:
                            addr = '%s%d' % (letter, hit.row() + 1)
                            if (ev.modifiers() & Qt.ShiftModifier
                                    and getattr(self, '_ref_anchor', '')
                                    and self._ref_anchor != addr):
                                ins = 'SUM(%s:%s)' % (self._ref_anchor, addr)
                            else:
                                ins = addr
                                self._ref_anchor = addr
                            pos = ed.cursorPosition()
                            text = ed.text()
                            if not text.strip():
                                ins = '=' + ins
                            ed.setText(text[:pos] + ins + text[pos:])
                            ed.setCursorPosition(pos + len(ins))
                            ed.setFocus()
                            self.status.showMessage('已插入单元格引用 %s' % ins, 2000)
                            return True
                except Exception:
                    pass
            if (et == QEvent.MouseButtonPress and ev.button() == Qt.LeftButton
                    and hasattr(self, 'table') and obj is self.table.viewport()):
                # V3.6.0：WPS 行为——多选/全选后普通左键点某格只选这一格。
                # Qt 默认会保留已有多选（落在已选格上视为准备拖动），导致右下角
                # 统计仍是整表数据，看起来像“统计了当前表格全部数据”。
                if not (ev.modifiers() & (Qt.ControlModifier | Qt.ShiftModifier)):
                    try:
                        hit = self.table.indexAt(ev.pos())
                        sel = self.table.selectionModel()
                        if (hit.isValid() and len(sel.selectedIndexes()) > 1
                                and hit in sel.selectedIndexes()):
                            sel.clearSelection()
                    except Exception:
                        pass
            if et == QEvent.MouseButtonPress and ev.button() == Qt.LeftButton:
                if not self._maximized:
                    d = self._hit_edge(ev.globalPos())
                    if d:
                        self._rs_dir = d
                        self._rs_gpos = ev.globalPos()
                        self._rs_geom = QRect(self.geometry())
                        return True          # 吃掉这次点击，避免影响控件
            elif et == QEvent.MouseMove:
                if self._rs_dir:
                    self._apply_resize(ev.globalPos())
                    return True
                if not self._maximized:
                    self._set_edge_cursor(self._hit_edge(ev.globalPos()))
                else:
                    self._set_edge_cursor('')
            elif et == QEvent.MouseButtonRelease:
                if self._rs_dir:
                    self._rs_dir = ''
                    self._rs_gpos = None
                    self._rs_geom = None
                    return True
            elif et == QEvent.Leave:
                self._set_edge_cursor('')
        except Exception:
            pass
        return super(MainWindow, self).eventFilter(obj, ev)

    def _is_table_wheel_target(self, obj):
        """滚轮事件是否发生在主表/冻结镜像上（含其视口与滚动条）。"""
        p = obj
        while p is not None:
            if p is getattr(self, 'table', None):
                return True
            fz = getattr(self, 'frozen', None)
            if fz is not None and p in (fz.fc, fz.fr, fz.fx):
                return True
            p = p.parent()
        return False

    def zoom_table(self, step):
        """Ctrl+滚轮缩放单元格显示：字号 ±1pt，手动行高/列宽按同比例缩放。"""
        table = getattr(self, 'table', None)
        if table is None:
            return
        old_pt = int(table.font().pointSize() or 10)
        new_pt = max(6, min(24, old_pt + int(step)))
        if new_pt == old_pt:
            return
        ratio = new_pt / float(old_pt)
        manual_cols = not bool(getattr(self, '_col_autofit', False))
        manual_rows = not bool(getattr(self, '_row_autofit', False))
        widths = ({c: table.columnWidth(c) for c in range(table.columnCount())}
                  if manual_cols else {})
        heights = ({r: table.rowHeight(r) for r in range(table.rowCount())}
                   if manual_rows else {})
        self._font_size = new_pt          # 仅内存生效，不写设置，重启恢复用户字体
        self._apply_table_font(table.font().family() or '微软雅黑', new_pt, refit=True)
        if manual_cols:
            for c, w in widths.items():
                table.setColumnWidth(c, max(40, int(round(w * ratio))))
        if manual_rows:
            for r, h in heights.items():
                table.setRowHeight(r, max(18, int(round(h * ratio))))
        fz = getattr(self, 'frozen', None)
        if fz is not None:
            try:
                fz.sync_widths()
                fz.sync_heights()
            except Exception:
                pass
        self.status.showMessage('表格显示：%d 号字（Ctrl+滚轮调整）' % new_pt, 1800)

    def remember_file(self, path):
        """记住当前工程文件，下次启动自动打开。"""
        self.last_file = path or ''
        self._set_setting('last_file', self.last_file)

    @staticmethod
    def name_from_path(path):
        return os.path.splitext(os.path.basename(path))[0]

    def restore_last_project(self):
        """启动时自动恢复上次保存/打开的工程，避免标题一直是“未命名工程”。"""
        path = self.last_file
        if not path or not os.path.isfile(path):
            return False
        try:
            self.project = Project.load(path)
            if (self.project.name or '').strip() in ('', '未命名工程'):
                self.project.name = self.name_from_path(path)
            self.current_file = path
            self.current_section = self.project.root
            # 上次选中的节点（例如数据所在的分项工程），恢复后直接打开它
            sid = self.settings.value('last_section', '') or ''
            sec = self.find_section(sid) if sid else None
            if sec is not None and self._section_has_data(sec):
                self.current_section = sec
            else:
                # 没记节点（或记的节点是空壳）时，自动落到内容最多的分部/分项，
                # 否则一打开就是空表，用户会以为数据丢了
                self.current_section = (self._pick_section_with_rows(None)
                                       or self.project.root)
            self._dirty = False
            self.refresh_tree()
            self.refresh_table()
            self.update_title()
            self.status.showMessage('已恢复上次打开的工程：%s' % os.path.basename(path), 5000)
            return True
        except Exception:
            return False

    # ---------------- UI ----------------
    @staticmethod
    def _section_has_data(sec):
        """节点里是否有“真正有内容”的行（不是空占位行）。"""
        for r in (getattr(sec, 'rows', None) or []):
            if any(str(getattr(r, k, '') or '').strip()
                   for k in ('code', 'name', 'formula', 'part', 'remark')):
                return True
        return False

    def _pick_section_with_rows(self, sec=None):
        """当前节点没有内容时，自动落到内容最多的分部/分项。

        打开工程后如果停在空的根节点（或只有空占位行）上，工作区会是一片空白，
        用户容易以为数据丢了，所以统一跳到真正有数据的节点（行最多的那个）。
        """
        if sec is not None and self._section_has_data(sec):
            return sec
        best = None
        try:
            for s in self.project.all_sections():
                if not self._section_has_data(s):
                    continue
                if best is None or len(s.rows) > len(best.rows):
                    best = s
        except Exception:
            pass
        return best or sec

    def _main_qss(self, table_pt=None):
        """主窗口样式表。表格字号参数化：表格字体设置（V2.8.2）动态重建，
        否则 QSS 里写死的 font-size 会覆盖 setFont。"""
        if table_pt is None:
            table_pt = getattr(self, '_font_size', 0) or 10
        return """
            QWidget { font-size: 10pt; }
            QMainWindow { background: #f5f6f8; }
            QTreeWidget { background: #ffffff; alternate-background-color: #f7f9fc;
                                        font-size: 10pt; }
            QTableWidget { background: #ffffff; alternate-background-color: #f7f9fc;
                                        font-size: %dpt; }
            QHeaderView::section { background: #f0e6c8; padding: 4px 5px;
                                   border: 1px solid #d8cfae; font-weight: 500;
                                   font-size: 10pt; color:#4a4020; }
            QTableWidget::item { padding: 3px 4px; }
            QTableWidget::item:selected { background: #f5e6a8; color: #222; }
            QTableWidget::item:hover { background: #faf6e2; }
            QLineEdit, QTextEdit { border: 1px solid #cfd4da; border-radius: 2px;
                                   padding: 3px 5px; font-size: 10pt; }
            QPushButton { border: 1px solid #cfd4da; border-radius: 3px;
                          padding: 3px 9px; background:#fff; font-size: 10pt; }
            QPushButton:hover { background:#eef3f8; }
            QLabel { font-size: 10pt; }
            QMenu { font-size: 10pt; }
            QMenu::item { padding: 4px 18px; }
        """ % int(max(6, min(24, table_pt)))

    def build_ui(self):
        self.setStyleSheet(self._main_qss())

        central = QWidget()
        central.setMouseTracking(True)     # 边缘拖拽缩放需要持续收到鼠标移动
        cv = QVBoxLayout(central)
        cv.setContentsMargins(0, 0, 0, 0)
        cv.setSpacing(0)

        # ===== 最上面一条：自绘标题栏 =====
        # 左：软件图标（橘黄底） + 软件名版本 | 工程文件名称 | [文件位置]；右：窗口按钮
        # V3.4.1：取消标题栏左侧的常用函数快捷按钮，也不挪到其它位置；
        #          函数仍通过“插入函数”入口和 F4–F7 使用。
        self.title_strip = TitleStrip(parent=self,
                                      icon_path=getattr(self, 'app_icon_path', ''))
        try:
            self.title_strip.minimizeRequested.connect(self._win_minimize)
            self.title_strip.maximizeRequested.connect(self.toggle_maximize)
            self.title_strip.closeRequested.connect(self._win_close)
        except Exception:
            pass
        cv.addWidget(self.title_strip, 0)
        self.update_title()

        # ===== Ribbon 工具栏 =====
        # V3.7.0：按成熟工程量软件的版面重排分组（文件 / 编辑 / 层级 / 剪贴板 / 选项），
        #           取消了“用户登录”这类与手算无关的入口。
        sections = {
            '计算书编辑': [
                ('文件', [
                    ('新建', 'new', self.new_project, 'Ctrl+N', True),
                    ('打开', 'open', self.open_project, 'Ctrl+O', True),
                    ('保存', 'save', self.save_project, 'Ctrl+S', True),
                    ('另存为', 'copy', self.save_as, '', False),
                    ('最近打开', 'open', self.show_recent, '', False),
                    ('备份目录', 'settings', self.open_backup_dir, '', False),
                    ('导入表格', 'open', self.import_table, '', False),
                ]),
                ('编辑', [
                    # V4.4：导航栏显示 / 收起（工作区左缘也有常驻开关，不会找不到）
                    ('导航栏', 'settings', self.toggle_nav_panel, '', False),
                    # V3.7.6：插入/添加计算式、插入明细、插入/添加分部
                    #         从工具栏取消（导航栏右键已有这些功能）；
                    #         F9 快捷键保留（窗口级 QShortcut，见下）
                    ('项目选项', 'settings', self.project_options, '', True),
                    ('用分部打新', 'copy', self.duplicate_section, '', False),
                    ('分部打断', 'delete', self.split_section_at_row, '', False),
                ]),
                ('图纸', [
                    ('图纸截图', 'add', self.capture_row_img, '', False),
                    # V3.7.6：「选择图纸」按钮取消（单元格右键「图纸」子菜单里仍可用）
                    ('图纸预览', 'doc', self.toggle_img_panel, '', False),
                ]),
                ('层级', [
                    ('上移', 'up', self.move_section_up, '', False),
                    ('下移', 'down', self.move_section_down, '', False),
                    ('升级', 'up', self.promote_section, '', False),
                    ('降级', 'down', self.demote_section, '', False),
                    ('特殊字符', 'settings', self.show_symbol_picker, '', False),
                    # V3.7.6：「注释标签」按钮取消，改到单元格右键菜单
                ]),
                ('剪贴板', [
                    ('复制', 'copy', self.copy_rows, 'Ctrl+C', False),
                    ('剪切', 'copy', self.cut_rows, 'Ctrl+X', False),
                    ('删除', 'delete', self.delete_rows, 'Ctrl+Delete', False),
                    ('粘贴', 'copy', self.paste_from_clipboard, 'Ctrl+V', True),
                    ('恢复', 'redo', self.redo, 'Ctrl+Y', False),
                    ('撤销', 'undo', self.undo, 'Ctrl+Z', False),
                ]),
                ('表格', [
                    ('查找替换', 'settings', self.find_replace, 'Ctrl+F', False),
                    ('层级设置', 'settings', self.level_setup, '', False),
                    ('表格字体', 'settings', self.font_setup, '', False),
                    ('格式刷', 'copy', self.start_format_painter, '', False),
                    ('排序', 'settings', self.sort_dialog, '', False),
                    ('筛选', 'settings', self.filter_dialog, '', False),
                    ('清除筛选', 'close', self.clear_filter, '', False),
                ]),
                ('选项', [
                    ('选项配置', 'settings', self.option_config, '', True),
                ]),
            ],
            '数据导出': [
                ('报表', [
                    ('查看报表', 'doc', self.view_report, '', True),
                    ('导出表格', 'export', self.export_excel, '', True),
                    ('数据汇总', 'calc', self.data_summary, '', True),
                ]),
                ('打印', [
                    ('打印', 'print', self.print_report, 'Ctrl+P', True),
                    ('打印预览', 'print', self.print_preview, '', True),
                    ('页面设置', 'settings', self.page_setup, '', True),
                ]),
            ],
            '关于产品': [
                ('关于', [
                    ('使用说明', 'doc', self.show_formula_help, '', True),
                    ('检查更新', 'update', self.check_update_manual, '', True),
                    ('关于产品', 'settings', self.show_about, '', False),
                    ('入群反馈', 'add', self.show_feedback_group, '', True),
                ]),
            ],
        }
        self.ribbon = RibbonWidget(self.app, sections, self)
        cv.addWidget(self.ribbon, 0, Qt.AlignTop)

        # 新建按钮：点击即弹“新建工程”（同时填写工程信息），不再挂下拉菜单
        for g in self.ribbon.pages['计算书编辑'].groups:
            for b in g.buttons:
                if b.text() == '新建':
                    self.btn_new = b
                    b.setToolTip('新建工程（Ctrl+N）—— 可填工程名称、建设单位、施工单位、'
                                 '设计单位、编制日期')
                elif b.text() == '导航栏':
                    # V4.4：可勾选按钮，勾着=显示导航栏
                    self.btn_nav_ribbon = b
                    b.setCheckable(True)
                    b.setChecked(True)
                    b.setToolTip('显示 / 收起左侧导航栏（项目结构）\n'
                                 '收起后仍可用工作区左缘的 ▶ 按钮展开')
        # 说明：撤销/恢复/查找的快捷键由工具条按钮自己注册（Ctrl+Z / Ctrl+Y / Ctrl+F），
        # 这里是窗口级生效的，不需要再额外注册 QShortcut（重复注册会互相冲突）。

        # F4~F7 括号快捷键：注册为窗口级快捷键，任何页签、任何输入位置都生效
        self.bracket_shortcuts = []
        for key, mode, label in (('F4', 'pre', '公式前插入 ()'),
                                 ('F5', 'cur', '插入点插入 ()'),
                                 ('F6', 'cur_sq', '插入点插入 []'),
                                 ('F7', 'end_sq', '末尾追加 []')):
            sc = QShortcut(QKeySequence(key), self)
            sc.setContext(Qt.WindowShortcut)
            sc.activated.connect(lambda m=mode: self.insert_bracket(m))
            sc.setWhatsThis(label)
            self.bracket_shortcuts.append(sc)

        # V3.7.6：工具栏「插入计算式」按钮取消后，F9 仍要保留，
        #         改注册为窗口级快捷键（原快捷键挂在按钮上，按钮删了就没了）
        sc_f9 = QShortcut(QKeySequence('F9'), self)
        sc_f9.setContext(Qt.WindowShortcut)
        sc_f9.activated.connect(self.insert_row_below)
        self.bracket_shortcuts.append(sc_f9)


        # 主工作区（三个页签内容，但工具条常驻）
        self.tabs = QTabWidget()
        self.tabs.tabBar().hide()  # 页签由 Ribbon 控制
        cv.addWidget(self.tabs, 1)
        self.setCentralWidget(central)

        # ===== 编辑页 =====
        page1 = QWidget()
        v1 = QVBoxLayout(page1)
        v1.setContentsMargins(2, 2, 2, 2)
        self.tabs.addTab(page1, '计算书编辑')

        # 左导航 + 右（公式栏 + 表格）左右分栏：
        # 导航栏从工作区顶部开始，公式辅助栏的左边与表格左边严格对齐
        main_split = QSplitter(Qt.Horizontal)
        # 三块之间只用一条 1px 细线分隔（省出横向空间给工作区）
        main_split.setHandleWidth(1)
        main_split.setChildrenCollapsible(False)
        main_split.setStyleSheet('QSplitter::handle { background:#dde3ea; }')
        v1.addWidget(main_split, 1)

        # 公式辅助输入栏（表格上方；可拖动分隔条调节高度）
        form_frame = QFrame()
        form_frame.setStyleSheet('background:#f0f0f0; border:1px solid #d8d8d8;')
        form_v = QVBoxLayout(form_frame)
        form_v.setContentsMargins(4, 2, 4, 2)
        form_v.setSpacing(2)

        # —— 快捷操作链接行 ——
        quick_bar = QFrame()
        quick_bar.setStyleSheet('QFrame { background:#eef2f7; border-bottom:1px solid #d6dbe1; }')
        qb = QHBoxLayout(quick_bar)
        qb.setContentsMargins(3, 0, 3, 0)
        qb.setSpacing(1)
        # 左侧导航收起后，这里出现“展开导航”按钮
        self.btn_nav_open = QPushButton('▶ 导航')
        self.btn_nav_open.setObjectName('quickLink')
        self.btn_nav_open.setFlat(True)
        self.btn_nav_open.setStyleSheet('QPushButton#quickLink { border:1px solid #c9d6e3;'
                                        ' border-radius:2px; background:#ffffff;'
                                        ' color:#24507a; font-size:8.5pt; padding:0px 4px; }'
                                        'QPushButton#quickLink:hover { background:#dce8f5; }')
        self.btn_nav_open.setToolTip('展开左侧导航栏')
        self.btn_nav_open.setVisible(False)
        self.btn_nav_open.clicked.connect(lambda: self.fold_nav(False))
        qb.addWidget(self.btn_nav_open)
        qb.addSpacing(4)
        quick_actions = [
            ('分类汇总', self.data_summary),
            ('打印选中区域', self.set_print_area),
            ('插入函数', self.show_function_picker),
            ('树形显示', self.toggle_tree_expand),
            ('选中行高亮', self.toggle_row_highlight, self._hilite_row),
            ('选中列高亮', self.toggle_col_highlight, self._hilite_col),
            ('F4 前置()', lambda: self.insert_bracket('pre')),
            ('F5 插入()', lambda: self.insert_bracket('cur')),
            ('F6 插入[]', lambda: self.insert_bracket('cur_sq')),
            ('F7 末尾[]', lambda: self.insert_bracket('end_sq')),
            ('列宽自适应', self.fit_column_widths),
            ('行高自适应', self.fit_row_heights),
        ]
        self._hilite_buttons = {}
        for item in quick_actions:
            text, slot = item[0], item[1]
            b = QPushButton(text)
            b.setObjectName('quickLink')
            b.setFlat(True)
            b.setStyleSheet('QPushButton#quickLink { border:1px solid transparent; background:transparent;'
                            ' color:#24507a; font-size:8.5pt; padding:0px 3px; text-align:left; }'
                            ' QPushButton#quickLink:hover { background:#dce8f5; border:1px solid #b8cde3; }'
                            ' QPushButton#quickLink:checked { background:#cfe0f2; border:1px solid #7ba3cc; }')
            b.setMinimumWidth(0)
            try:
                b.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
            except Exception:
                pass
            if len(item) >= 3:
                # 可勾选开关（列高亮）：用 toggled 传勾选态，按钮外观即启用状态
                b.setCheckable(True)
                b.setChecked(bool(item[2]))
                self._hilite_buttons[text] = b
                b.toggled.connect(lambda checked=False, sl=slot: sl(checked))
            else:
                b.clicked.connect(lambda checked=False, sl=slot: sl())
            qb.addWidget(b)
        # —— V5.1：内置常用函数（放在「行高自适应」右边）——
        sep = QLabel('│')
        sep.setStyleSheet('color:#c3ccd8; font-size:8.5pt;')
        qb.addWidget(sep)
        for text, tip, tmpl in QUICK_FUNCTIONS:
            fb = QPushButton(text)
            fb.setObjectName('quickFunc')
            fb.setFlat(True)
            fb.setStyleSheet('QPushButton#quickFunc { border:1px solid #b9cfe3;'
                             ' border-radius:2px; background:#eaf2fb; color:#1d4e79;'
                             ' font-size:8.5pt; padding:0px 6px; }'
                             'QPushButton#quickFunc:hover { background:#d5e6f7;'
                             ' border-color:#7ba3cc; }')
            fb.setToolTip('%s\n点击把函数模板插到光标处' % tip)
            fb.clicked.connect(lambda checked=False, t=tmpl: self.insert_quick_function(t))
            qb.addWidget(fb)
        qb.addStretch(1)
        # 分类汇总改成弹窗后，这里不再有“展开汇总”按钮
        self.btn_sum_open = QPushButton('汇总 ▶')
        self.btn_sum_open.setObjectName('quickLink')
        self.btn_sum_open.setFlat(True)
        self.btn_sum_open.setStyleSheet('QPushButton#quickLink { border:1px solid #c9d6e3;'
                                        ' border-radius:2px; background:#ffffff;'
                                        ' color:#24507a; font-size:8.5pt; padding:0px 4px; }'
                                        'QPushButton#quickLink:hover { background:#dce8f5; }')
        self.btn_sum_open.setToolTip('弹出分类汇总窗口')
        self.btn_sum_open.setVisible(False)
        self.btn_sum_open.clicked.connect(lambda: self.fold_summary(False))
        qb.addWidget(self.btn_sum_open)
        # 快捷链接行放进横向滚动区：链接再多也不会把整块工作区的最小宽度撑大
        # （否则左右面板会被挤到最窄）
        quick_scroll = QuickScroll(quick_bar)
        form_v.addWidget(quick_scroll)

        fh = QHBoxLayout()
        fh.setContentsMargins(2, 3, 2, 2)
        fh.setSpacing(4)
        lb_formula = QLabel('公式辅助输入（计算公式 / 备注 / 自定义列）：')
        lb_formula.setAlignment(Qt.AlignLeft | Qt.AlignTop)
        lb_formula.setContentsMargins(0, 4, 0, 0)
        fh.addWidget(lb_formula)
        self.formula_help = FormulaEdit(self.apply_formula_help)
        self.formula_help.setPlaceholderText('选中「计算公式」「备注」或自定义列的单元格，这里会同步显示并着色；也可直接在此输入')
        self.formula_help.setStyleSheet('background:#f7f7f7; color:#888;')
        self.formula_help.setMaximumHeight(64)
        self.formula_help.setReadOnly(True)
        self.formula_help.text_changed.connect(self.on_formula_help_text)
        self.formula_highlighter = FormulaHighlighter(self.formula_help.document())
        fh.addWidget(self.formula_help, 1)
        btn_write = QPushButton('写入')
        btn_write.clicked.connect(self.apply_formula_help)
        fh.addWidget(btn_write)
        form_v.addLayout(fh)
        self.formula_dock = form_frame

        # ===== 左：项目结构（导航栏，顶到工作区最上沿）=====
        left = QFrame()
        lv = QVBoxLayout(left)
        lv.setContentsMargins(0, 0, 0, 0)
        # 标题行：左边“项目结构”，右边一个收起按钮（分隔改成 1px 细线后按钮挪到这里）
        lhead = QHBoxLayout()
        lhead.setContentsMargins(4, 1, 3, 1)
        lhead.setSpacing(4)
        lb_tree = QLabel('项目结构')
        lhead.addWidget(lb_tree)
        lhead.addStretch(1)
        self.btn_nav_fold = self._mini_btn('◀', '收起左侧导航（工作区变宽）')
        self.btn_nav_fold.clicked.connect(lambda: self.fold_nav(True))
        lhead.addWidget(self.btn_nav_fold)
        lv.addLayout(lhead)
        self.tree = QTreeWidget()
        # V3.6.0：导航栏不再显示“层级”列，只保留名称；内部层级关系照常保留
        self.tree.setColumnCount(1)
        self.tree.setHeaderLabels(['名称'])
        self.tree.setMinimumWidth(200)
        th = self.tree.header()
        th.setStretchLastSection(True)
        th.setSectionResizeMode(0, QHeaderView.Interactive)
        self.tree.setColumnWidth(0, 220)
        # 导航栏（含表头）统一常规字重，不用加粗
        # V3.7.4：节点行高按名称字体实际高度收紧（以前默认行距偏大，一屏放不下几个节点）
        _fm = self.tree.fontMetrics()
        _ih = max(18, _fm.height() + 2)
        self.tree.setStyleSheet('QHeaderView::section { font-weight: 400; }'
                                'QTreeWidget::item { height: %dpx; }' % _ih)
        self.tree.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tree.customContextMenuRequested.connect(self.tree_menu)
        self.tree.currentItemChanged.connect(self.on_tree_select)
        self.tree.itemDoubleClicked.connect(self._on_tree_double)
        # 项目结构树：Ctrl+C 复制节点、Ctrl+V 粘贴节点（复制/粘贴的入口都在右键菜单里）
        sc_copy = QShortcut(QKeySequence.Copy, self.tree)
        sc_copy.setContext(Qt.WidgetShortcut)
        sc_copy.activated.connect(self.copy_tree_section)
        sc_paste = QShortcut(QKeySequence.Paste, self.tree)
        sc_paste.setContext(Qt.WidgetShortcut)
        sc_paste.activated.connect(lambda: self.paste_tree_section('child'))
        # 导航树与常量框之间放可拖动分隔条：常量框高度可自由拉伸
        left_split = QSplitter(Qt.Vertical)
        left_split.setChildrenCollapsible(False)
        tree_box = QWidget()
        tb = QVBoxLayout(tree_box)
        tb.setContentsMargins(0, 0, 0, 0)
        tb.addWidget(self.tree, 1)
        left_split.addWidget(tree_box)

        # 导航树 / 常量框之间的折叠条：条上两个小按钮，可收起 / 展开常量框
        self.const_strip = FoldStrip(vertical=False, fold_text='▾', open_text='▴',
                                     fold_tip='收起常量框（导航栏变高）',
                                     open_tip='展开常量框')
        self.const_strip.btn_fold.clicked.connect(lambda: self.fold_const(True))
        self.const_strip.btn_open.clicked.connect(lambda: self.fold_const(False))
        left_split.addWidget(self.const_strip)

        const_box = QWidget()
        cbv = QVBoxLayout(const_box)
        cbv.setContentsMargins(0, 0, 0, 0)
        cbv.setSpacing(1)
        # 常量框上方一排“新建常量 / 删除 / 导出常量”
        chead = QHBoxLayout()
        chead.setContentsMargins(4, 1, 2, 1)
        chead.setSpacing(4)
        self.btn_const_add = self._link_btn('新建常量', '新建一条常量（也可双击表格空白处）',
                                            self.add_constant, 'ab')
        self.btn_const_del = self._link_btn('删除', '删除选中的常量行', self.del_constant, '✕')
        self.btn_const_exp = self._link_btn('导出常量', '把常量导出成 CSV（WPS/Excel 可打开）',
                                            self.export_constants, '⇩')
        for b in (self.btn_const_add, self.btn_const_del, self.btn_const_exp):
            chead.addWidget(b)
        chead.addStretch(1)
        self.btn_const_more = self._mini_btn('▾', '更多：批量编辑 / 插入钢筋单重模板 / 清空')
        self.btn_const_more.setPopupMode(QToolButton.InstantPopup)
        self.btn_const_more.setMenu(self.const_menu())
        chead.addWidget(self.btn_const_more)
        cbv.addLayout(chead)
        self.const_list = ConstGrid(self.edit_constants)
        self.const_list.setMinimumHeight(48)
        self.const_list.setToolTip('常量全部由自己定义：双击单元格改代码 / 值 / 说明\n'
                                   '右键：新建、删除、批量编辑\n'
                                   '公式用法：@层高×4、@Φ8×12')
        self.const_list.changed.connect(self.on_constants_changed)
        cbv.addWidget(self.const_list, 1)
        left_split.addWidget(const_box)
        left_split.setStretchFactor(0, 1)
        left_split.setStretchFactor(2, 0)
        left_split.setHandleWidth(5)
        sizes = self.settings.value('left_split_sizes')
        try:
            sizes = [int(x) for x in (sizes or [])]
        except (TypeError, ValueError):
            sizes = []
        if len(sizes) != 3 or min(sizes) <= 0:
            sizes = [520, 19, 180]
        left_split.setSizes(sizes)
        self._const_h = sizes[2]          # 常量框高度（收起 / 展开时复原用）
        self.left_split = left_split
        self.const_box = const_box
        lv.addWidget(left_split, 1)
        left.setMinimumWidth(220)
        self.left_frame = left
        main_split.addWidget(left)

        # ===== 右：公式辅助栏 + 表格（上下分栏，公式栏左边与表格对齐）=====
        right = QWidget()
        rv = QVBoxLayout(right)
        rv.setContentsMargins(0, 0, 0, 0)
        rv.setSpacing(0)
        # V4.4：工作区左缘的常驻窄条——导航栏开关永远在同一个位置，
        #        收起导航后（哪怕正在单位工程汇总视图、公式栏被隐藏）也能一键展开
        right_row = QHBoxLayout()
        right_row.setContentsMargins(0, 0, 0, 0)
        right_row.setSpacing(0)
        rv.addLayout(right_row)
        self.nav_strip = NavStrip(self.toggle_nav_panel)
        right_row.addWidget(self.nav_strip)
        right_split = QSplitter(Qt.Vertical)
        right_row.addWidget(right_split, 1)
        right_split.addWidget(form_frame)

        table_host = QWidget()
        th = QVBoxLayout(table_host)
        th.setContentsMargins(0, 0, 0, 0)
        th.setSpacing(0)
        self.table = PasteTableWidget(self.paste_text, self.insert_row_below, self.delete_selection)
        self.table.on_paste = self.paste_dispatch   # V3.3：内部结构化数据 / 外部文本统一入口
        self.table.on_enter_last = self.enter_on_last_row
        self.table.on_copy = self.copy_cells
        self.table.on_copy = self.copy_cells
        self.table.on_cut = self.cut_rows
        self.table.on_escape = self.cancel_painter
        self.table.on_fill_apply = self.apply_fill_drag
        self.table.on_paint_apply = self.painter_apply
        # 自定义表头：用户一旦手动拖列宽，就自动关闭“列宽自适应”，避免布局抢回去
        fhdr = FitHeader(Qt.Horizontal, self.table)
        fhdr.on_manual_resize = self._col_autofit_off
        self.table.setHorizontalHeader(fhdr)
        self.table.on_resize = self._on_table_resized
        self.table.setColumnCount(len(self.project.columns))
        self.table.setHorizontalHeaderLabels([c['title'] for c in self.project.columns])
        self.table.horizontalHeader().setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.horizontalHeader().customContextMenuRequested.connect(self.header_menu)
        # 行号列右键：插入/删除行、行底色、行高自适应
        self.table.verticalHeader().setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.verticalHeader().customContextMenuRequested.connect(self.row_menu)
        # 冻结窗格（V3.2）：镜像表滚动/几何/编辑联动
        from ui_freeze import FrozenPanes
        self.frozen = FrozenPanes(self.table)
        self.table.viewport().installEventFilter(self)
        self.table.verticalScrollBar().valueChanged.connect(self.frozen.sync_v)
        self.table.horizontalScrollBar().valueChanged.connect(self.frozen.sync_h)
        self.table.horizontalHeader().sectionResized.connect(
            lambda *_: self.frozen.sync_widths())
        self.table.on_edit_begin = lambda idx: self.frozen.hide_for_edit()
        # 表格左上角（全选角）右键菜单：首次在 refresh_table 里接线（见 _ensure_corner_menu）。
        # V3.7.4 修复：以前只在 build_ui 时 findChild 一次，角标按钮当时可能还没被
        # Qt 创建出来（或随后被重建），连接丢失 → 运行时右键角标毫无反应。
        self._corner_btn = None
        self._ensure_corner_menu()
        self.table.setAlternatingRowColors(True)
        self.table.setWordWrap(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectItems)
        # 单击只选中、不进编辑：Ctrl+C 直接复制选中区域（WPS/Excel 同款）。
        # 双击 / F2 才进入单元格编辑。
        self.table.setEditTriggers(QAbstractItemView.DoubleClicked |
                                   QAbstractItemView.EditKeyPressed)
        # 实时双向同步：公式列单元格编辑时逐字同步到辅助框
        self.table.setItemDelegate(LiveSyncDelegate(self))
        # V3.7.4 修复：closeEditor 必须接在“最终使用”的代理上——以前接在默认代理
        # 上（setItemDelegate 换成 LiveSyncDelegate 后旧连接失效），导致编辑过一次
        # 单元格后冻结镜像被 hide_for_edit 隐藏且再也不恢复，滚动时冻结区消失。
        self.table.itemDelegate().closeEditor.connect(
            lambda *_: self._after_cell_editor_closed())
        # V3.7.4：任一行行高变化（编辑换行/自适应/缩放）→ 同步冻结镜像该行行高
        self.table.verticalHeader().sectionResized.connect(
            lambda _log, _old, _new: self.frozen.sync_one_height(_log, _new))
        self.table.itemChanged.connect(self.on_cell_changed)
        self.table.currentCellChanged.connect(self.on_cell_cursor)
        # V3.7.5：图纸列双击 = 有图放大查看 / 无图直接截图
        self.table.cellDoubleClicked.connect(self.on_img_cell_double_click)
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self.table_menu)
        # 列可拖动
        self.table.horizontalHeader().setSectionsMovable(True)
        self.table.horizontalHeader().setStretchLastSection(False)
        # 仿 WPS：双击列/行分隔线即自适应该列列宽 / 该行行高
        self.table.horizontalHeader().sectionHandleDoubleClicked.connect(
            lambda idx: self.fit_column_widths([idx]))
        self.table.verticalHeader().sectionHandleDoubleClicked.connect(
            lambda idx: self.fit_row_heights([idx]))
        # 列宽变化（手动拖动 / 自动排版）后，自动行高模式下按新宽度重新折行
        self.table.horizontalHeader().sectionResized.connect(self._on_col_width_changed)

        # V3.9.2：WPS 式列字母标尺（A/B/C…，与公式引用一致），贴在表头上方
        from ui_letters import ColumnLetterBar
        self.letter_bar = ColumnLetterBar(self)
        th.addWidget(self.letter_bar, 0)

        # 表格直接占满右侧（备注就在表格“备注”列里编辑）
        th.addWidget(self.table, 1)
        # V4.2：选中单位工程节点时改用汇总视图（带自动序号、导出/复制/打印）
        self.unit_summary = UnitSummaryWidget(self)
        th.addWidget(self.unit_summary, 1)
        self.unit_summary.hide()
        right_split.addWidget(table_host)
        right_split.setStretchFactor(0, 0)
        right_split.setStretchFactor(1, 1)
        right_split.setSizes([86, 700])
        self.right_split = right_split
        self.work_pane = right
        main_split.addWidget(right)

        # ===== V3.7.5：最右侧图纸预览面板（跟随选中行，点击放大） =====
        self.img_panel = PreviewPanel()
        self.img_panel.open_requested.connect(self.view_row_img)
        self.img_panel.hide_requested.connect(lambda: self.toggle_img_panel(False))
        main_split.addWidget(self.img_panel)

        # ===== 分类汇总：V3.7.0 起不再停靠在右侧，改为弹窗（右键单元格即可打开）=====
        self.summary_panel = SummaryPanel(self)
        self.summary_panel.setVisible(False)

        main_split.setStretchFactor(0, 0)
        main_split.setStretchFactor(1, 1)
        # 记住用户拖出来的宽度，收起 / 展开时复原
        self._nav_folded = False
        self._sync_nav_strip()
        self._sum_folded = True          # 汇总已是弹窗，视作“已收起”
        self._sum_max = False
        self._const_folded = False
        self._left_width = int(self.settings.value('main_left_w', 300) or 300)
        self._sum_width = int(self.settings.value('main_sum_w', 300) or 300)
        if os.environ.get('CALCBOOK_NO_RESTORE'):
            # 自动化测试时不读用户的面板宽度，避免被历史脏数据影响
            self._left_width = 300
            self._sum_width = 300
        self._applying_sizes = True
        try:
            main_split.setSizes([self._left_width, 1400])
        finally:
            self._applying_sizes = False
        main_split.splitterMoved.connect(self._remember_split_widths)
        self.main_split = main_split

        # V3.7.5：图纸预览面板默认显示（记住用户上次的开/关选择）
        try:
            vis = True
            if not os.environ.get('CALCBOOK_NO_RESTORE'):
                vis = self.settings.value('img_panel_visible', True, type=bool)
            self.img_panel.setVisible(bool(vis))
        except Exception:
            self.img_panel.setVisible(True)

        self.status = QStatusBar()
        self.setStatusBar(self.status)
        # V3.5.0：右下角不再显示分部小计，改为 WPS 式选区统计（求和/平均值/计数）
        self.lbl_sel_stats = QLabel('')
        self.lbl_sel_stats.setStyleSheet(
            'color:#1f5f99; font-weight:600; padding-left:10px; padding-right:6px;')
        self.status.addPermanentWidget(self.lbl_sel_stats)
        self.lbl_status = QLabel('就绪')
        # 放到状态栏右侧（永久部件）：临时提示在左侧显示，两者不会叠在一起
        self.lbl_status.setStyleSheet('color:#555; padding-right:6px;')
        self.status.addPermanentWidget(self.lbl_status)
        self.table.selectionModel().selectionChanged.connect(self.update_selection_stats)
        self.table.itemSelectionChanged.connect(self.update_selection_stats)

        # 报表页：工具条 + 可拖动页边距的纸张预览
        page2 = QWidget()
        v2 = QVBoxLayout(page2)
        v2.setContentsMargins(0, 0, 0, 0)
        self.preview_pane = PrintPreviewPane(self)
        self.report_preview = self.preview_pane   # 兼容旧引用
        v2.addWidget(self.preview_pane)
        self.tabs.addTab(page2, '报表导出')

        # ===== 使用说明页（内嵌帮助） =====
        page3 = QWidget()
        v3 = QVBoxLayout(page3)
        self.help_view = QTextEdit()
        self.help_view.setReadOnly(True)
        self.help_view.setHtml(self.help_html())
        v3.addWidget(self.help_view)
        self.tabs.addTab(page3, '使用说明')

        # Ribbon 页签切换联动主工作区
        self.ribbon.tab_group.buttonClicked.connect(self.on_ribbon_tab)

    # ---------------- 面板收起 / 展开（分割条上的小按钮）----------------
    def _mini_btn(self, text, tip, slot=None):
        """左侧常量框标题行上的小方块按钮。"""
        b = QToolButton(self)
        b.setText(text)
        b.setToolTip(tip)
        b.setCursor(Qt.PointingHandCursor)
        b.setAutoRaise(True)
        b.setFixedSize(20, 20)
        b.setStyleSheet('QToolButton { border:1px solid #d5dbe2; border-radius:2px; '
                        'background:#fff; color:#3c6b9c; font-size:10pt; padding:0; }'
                        'QToolButton:hover { background:#e8f0fa; border-color:#9dbce0; }')
        if slot is not None:
            b.clicked.connect(lambda checked=False: slot())
        return b

    def _link_btn(self, text, tip, slot, icon=''):
        """文字按钮（常量框上方“新建常量 / 删除 / 导出常量”）。"""
        b = QToolButton(self)
        b.setText(('%s %s' % (icon, text)) if icon else text)
        b.setToolTip(tip)
        b.setCursor(Qt.PointingHandCursor)
        b.setAutoRaise(True)
        b.setStyleSheet('QToolButton { border:none; background:transparent; color:#24507a;'
                        ' font-size:9pt; padding:1px 3px; }'
                        'QToolButton:hover { background:#dce8f5; border-radius:2px; }')
        b.clicked.connect(lambda checked=False: slot())
        return b

    def const_menu(self):
        """常量框“⋯”菜单：批量编辑 / 钢筋单重模板 / 清空。"""
        m = QMenu(self)
        m.addAction('批量编辑 / 粘贴常量…', self.edit_constants)
        m.addAction('插入常用钢筋单重（14 条模板）', self.insert_rebar_template)
        m.addSeparator()
        m.addAction('清空全部常量', self.clear_constants)
        return m

    def showEvent(self, event):
        super().showEvent(event)
        # 自绘标题栏（无边框）默认不在任务栏显示，这里补上 WS_EX_APPWINDOW；
        # showEvent 之后 Qt 还会再套一次窗口样式，所以延后一拍再补一次
        self._ensure_taskbar_entry()
        try:
            QTimer.singleShot(0, self._ensure_taskbar_entry)
        except Exception:
            pass
        # 首次显示后按真实窗口宽度重排一次（build_ui 时窗口还没定尺寸，
        # 直接 setSizes 会被按比例压缩，导致左侧面板偏窄）
        if not getattr(self, '_sizes_applied', False):
            self._sizes_applied = True
            QTimer.singleShot(0, self._apply_initial_sizes)

    def _apply_initial_sizes(self, tries=0):
        """窗口真正布局好后再排一次分栏尺寸。

        坑：build_ui 里窗口还没 lay out，此时 setSizes 会被按比例压缩成很小的值，
        之后窗口变大只会把多出来的空间分给 stretch 部件（工作区），面板就保持极窄。
        所以这里要等 main_split 有真实宽度后再设置；不行就延时重试。
        """
        try:
            ok_w = self.main_split.width() >= max(600, int(self.width() * 0.7))
            ok_h = self.left_split.height() >= max(260, int(self.height() * 0.45))
            if not (ok_w and ok_h):
                if tries < 25:
                    QTimer.singleShot(60, lambda: self._apply_initial_sizes(tries + 1))
                return
            self._sync_main_sizes()
            self._sync_left_sizes()
        except Exception:
            log_exception('分栏初始尺寸')

    def _set_setting(self, key, value):
        """写设置。测试模式（CALCBOOK_NO_RESTORE=1）下不写，
        免得自动化测试把用户的窗口尺寸 / 面板宽度 / 自适应开关改掉。"""
        if os.environ.get('CALCBOOK_NO_RESTORE'):
            return
        try:
            self.settings.setValue(key, value)
        except Exception:
            pass

    def _remember_split_widths(self, pos, index):
        """记住用户拖出来的面板宽度 / 高度，收起后再展开能复原。

        注意：程序里调 setSizes() 时也可能触发 splitterMoved（Qt 实现细节），
        那样会把中间状态的宽度当成“用户拖出来的宽度”，所以只在真的按住鼠标拖动时记录。
        """
        if getattr(self, '_applying_sizes', False):
            return
        if not (QApplication.mouseButtons() & Qt.LeftButton):
            return
        try:
            s = self.main_split.sizes()
            if len(s) >= 2:
                if s[0] >= 120:
                    self._left_width = s[0]
        except Exception:
            pass

    def _fold(self, which, hide):
        """统一收起 / 展开；用“折叠状态”标志判断，避免窗口未显示时 isVisible() 恒 False。"""
        attr = '_%s_folded' % which
        if which == 'sum':
            # V3.7.0：分类汇总已改成弹窗，“展开”就是把弹窗叫出来（可反复打开）
            setattr(self, attr, bool(hide))
            if hide:
                self.close_summary_dialog()
            else:
                self.open_summary_dialog()
            return True
        if hide == getattr(self, attr):
            return False
        setattr(self, attr, hide)
        if which == 'nav':
            self.left_frame.setVisible(not hide)
            self.btn_nav_open.setVisible(hide)      # 收起后工作区左上角出现“展开导航”
            self._sync_nav_strip()
            self._sync_main_sizes()
            try:
                self.status.showMessage(
                    '已收起左侧导航栏：点工作区左缘的 ▶ 按钮（或 Ribbon「导航栏」）可随时展开'
                    if hide else '已展开左侧导航栏', 6000)
            except Exception:
                pass
        else:
            self.const_box.setVisible(not hide)
            self.const_strip.set_folded(hide)
            self._sync_left_sizes()
        return True

    def _sync_nav_strip(self):
        """工作区左缘的导航开关条跟着导航状态走（收起时显示 ▶）。"""
        strip = getattr(self, 'nav_strip', None)
        if strip is not None:
            strip.set_state(bool(self._nav_folded))
        btn = getattr(self, 'btn_nav_ribbon', None)
        if btn is not None:
            try:
                btn.setChecked(not self._nav_folded)
            except Exception:
                pass

    def toggle_nav_panel(self):
        """导航栏显示 / 收起切换（工作区左缘窄条、Ribbon 按钮共用）。"""
        self.fold_nav(not self._nav_folded)
        return self._nav_folded

    def fold_nav(self, hide=None):
        """收起 / 展开左侧导航栏。"""
        if hide is None:
            hide = not self._nav_folded
        if hide and not self._nav_folded and self.left_frame.width() > 60:
            self._left_width = self.left_frame.width()
        self._fold('nav', hide)

    def fold_summary(self, hide=None):
        """分类汇总：V3.7.0 起改为弹窗，这里负责打开 / 关闭弹窗。"""
        if hide is None:
            hide = False          # 默认打开
        self._fold('sum', bool(hide))

    def open_summary_dialog(self):
        """弹出“分类汇总”窗口（右键单元格、工具栏按钮都走这里）。

        用非模态窗口：汇总开着也能继续编辑表格，关闭时窗口隐藏不销毁。
        """
        dlg = getattr(self, '_summary_dialog', None)
        if dlg is not None:
            try:
                dlg.show()
                dlg.raise_()
                dlg.activateWindow()
                dlg.panel.refresh()
                return
            except Exception:
                self._summary_dialog = None
        dlg = SummaryDialog(self)
        self._summary_dialog = dlg
        dlg.show()
        dlg.raise_()

    def close_summary_dialog(self):
        dlg = getattr(self, '_summary_dialog', None)
        if dlg is not None:
            try:
                dlg.hide()
            except Exception:
                pass

    def toggle_summary_max(self, on=None):
        """放大 / 还原分类汇总弹窗。"""
        dlg = getattr(self, '_summary_dialog', None)
        if dlg is None:
            return
        on = (not dlg.isMaximized()) if on is None else bool(on)
        if on:
            dlg.showMaximized()
        else:
            dlg.showNormal()

    def fold_const(self, hide=None):
        """收起 / 展开左下常量框。"""
        if hide is None:
            hide = not self._const_folded
        if hide and not self._const_folded and self.const_box.height() > 60:
            self._const_h = self.const_box.height()
        self._fold('const', hide)

    def _sync_main_sizes(self):
        """左导航 / 工作区两块按记录宽度分配（窗口太窄时按比例让位）。"""
        total = self.main_split.width()
        if total < 480:
            return
        HANDLE = 1                  # 一个 1px 细线分隔
        lw = self._left_width if not self._nav_folded else 0
        room = total - HANDLE - 260           # 留给工作区的最小空间
        if room > 0 and lw > room:
            lw = int(room)
        ww = max(160, total - lw - HANDLE)
        self._applying_sizes = True
        try:
            self.main_split.setSizes([lw, ww])
        finally:
            self._applying_sizes = False

    def _sync_left_sizes(self):
        """导航树 / 常量框按记录高度分配。"""
        h = self.left_split.height()
        if h < 120:
            return
        ch = self._const_h if not self._const_folded else 0
        ch = max(0, min(ch, h - 120 - 19))
        th = max(60, h - ch - 19 - 2)
        self._applying_sizes = True
        try:
            self.left_split.setSizes([th, 19, ch])
        finally:
            self._applying_sizes = False

    # ---------------- 常量：自定义 / 增删 / 模板 ----------------
    def add_constant(self):
        self.const_list.add_row()

    def del_constant(self):
        if not self.const_list.remove_current_row():
            self.status.showMessage('请先在常量框里选中要删除的行', 3000)

    def on_constants_changed(self):
        """常量框里改了代码/数值/说明 → 写回工程并重算。"""
        if self._loading:
            return
        self.push_undo_coalesce('改常量')
        rows = self.const_list.rows()
        consts, notes = {}, {}
        for name, txt, note in rows:
            try:
                consts[name] = float(txt)
            except (TypeError, ValueError):
                continue
            if note:
                notes[name] = note
        self.project.constants = consts
        self.project.constant_notes = notes
        self.project.recalc()
        self._update_value_cells()
        self._dirty = True
        self.schedule_summary_refresh()
        self.status.showMessage('常量已更新（%d 条）' % len(consts), 2500)

    def insert_rebar_template(self):
        """插入常用钢筋单重模板（只是模板，用户可随意改 / 删）。"""
        consts = dict(self.project.constants or {})
        notes = dict(self.project.constant_notes or {})
        added = 0
        for k, v in REBAR_CONSTANTS:
            if k not in consts:
                consts[k] = v
                notes.setdefault(k, '钢筋单重 kg/m')
                added += 1
        if not added:
            self.status.showMessage('常用钢筋单重已经在常量里了', 3000)
            return
        self.push_undo('插入钢筋单重')
        self.project.constants = consts
        self.project.constant_notes = notes
        self.update_constants_display()
        self.project.recalc()
        self._update_value_cells()
        self._dirty = True
        self.status.showMessage('已插入 %d 条钢筋单重常量（可自行修改或删除）' % added, 4000)

    def export_constants(self):
        """导出常量（CSV，可用 WPS/Excel 打开，也可再粘回来）。"""
        if not self.project.constants:
            QMessageBox.information(self, APP_NAME, '还没有常量可导出。')
            return
        name = (self.project.name or '工程量') + '-常量.csv'
        path, _ = QFileDialog.getSaveFileName(self, '导出常量', name,
                                              'CSV 文件 (*.csv);;所有文件 (*)')
        if not path:
            return
        if not path.lower().endswith('.csv'):
            path += '.csv'
        try:
            import csv
            with open(path, 'w', newline='', encoding='utf-8-sig') as f:
                w = csv.writer(f)
                w.writerow(['常量代码', '值', '说明'])
                for k, v in self.project.constants.items():
                    w.writerow([k, fmt_const(v),
                                (self.project.constant_notes or {}).get(k, '')])
        except Exception as e:
            QMessageBox.critical(self, '导出失败', str(e))
            return
        self.status.showMessage('常量已导出：' + os.path.basename(path), 5000)

    def clear_constants(self):
        if not self.project.constants:
            return
        if QMessageBox.question(self, '清空常量',
                                '确定要清空全部 %d 条常量吗？\n（公式里引用的 @代码 会红色提示）'
                                % len(self.project.constants),
                                QMessageBox.Yes | QMessageBox.No,
                                QMessageBox.No) != QMessageBox.Yes:
            return
        self.push_undo('清空常量')
        self.project.constants = {}
        self.project.constant_notes = {}
        self.update_constants_display()
        self.project.recalc()
        self._update_value_cells()
        self._dirty = True

    def on_ribbon_tab(self, btn):
        name = btn.text()
        self.ribbon.show_page(name)
        mapping = {'计算书编辑': 0, '公式编辑': 0, '数据导出': 1, '数据输出': 1, '关于产品': 2}
        idx = mapping.get(name, 0)
        if idx == 1:
            # V3.7.0：数据导出页一进来先弹“查看报表”（表格化的工程量报表），
            # 打印预览不再是进入该页的第一件事，改由 Ribbon 上的「打印预览」按钮调用。
            self.tabs.setCurrentIndex(0)
            self.view_report()
            return
        self.tabs.setCurrentIndex(idx)
        if idx == 2:
            self.show_formula_help()

    def help_html(self):
        """软件内嵌「使用说明」页：按当前功能完整重写。"""
        return ('<h2 style="color:#2f5597;">工程量计算书 V%s · 使用说明</h2>' % APP_VER) + """
        <p>本软件用于工程量清单计算、分类汇总、报表打印与 Excel 导出，纯本地运行、无需联网。以下内容按当前界面功能整理。</p>

        <h3 style="color:#2f5597;">一、快速开始</h3>
        <ul>
        <li>双击 <code>工程量计算书.exe</code> 直接运行，免安装、无需 Python 环境。</li>
        <li>点工具栏「新建」，填写工程名称（必填）、建设单位、施工单位、设计单位、编制日期等，确定后即创建工程。</li>
        <li>在左侧树右键「新建分部 / 新建子分部」建立层级，再在表格逐行填写编号、项目名称、部位、计算公式、单位、备注。</li>
        <li>公式写完自动算出工程量，每个分部自动汇总「小计」；勾选「不计」的行不参与汇总。</li>
        <li>点「保存」生成 <code>.gcls</code> 工程文件；点「数据导出 →「导出表格」」生成 xlsx，WPS / Excel 都能打开；点「查看报表」先看表格化的工程量报表再打印。</li>
        </ul>

        <h3 style="color:#2f5597;">二、界面布局与标题栏</h3>
        <ul>
        <li>最上面是自绘标题栏：左端显示<b>橘黄底的软件图标</b> → 软件名与版本 → 工程文件名称 → <code>[文件存放详细地址]</code>；不再显示常用函数快捷按钮；最右端是最小化 / 最大化 / 关闭。未保存的工程显示 <code>[未保存]</code>。</li>
        <li>标题栏空白处按住可拖动窗口，双击最大化 / 还原；鼠标移到窗口边缘可拖拽调整大小。路径过长时中间省略，鼠标悬停可看全路径。</li>
        <li>Ribbon 三个页签：<b>计算书编辑</b>、<b>数据导出</b>、<b>关于产品</b>。「计算书编辑」按成熟工程量软件的版面分为 <b>文件 / 编辑 / 图纸 / 层级 / 剪贴板 / 表格 / 选项</b> 组：文件（新建、打开、保存、另存为、最近打开、备份目录、导入表格）；编辑（<b>导航栏</b>、项目选项、用分部打新、分部打断——<b>插入 / 添加计算式、插入明细、插入 / 添加分部等按钮 V3.7.6 起取消，这些功能导航栏右键都有</b>，F9 快捷键保留）；图纸（图纸截图、图纸预览开关）；层级（上移、下移、升级、降级、特殊字符——注释标签移到单元格右键）；剪贴板（复制、剪切、删除、粘贴、恢复、撤销）；表格（查找替换、层级设置、表格字体、格式刷、排序、筛选、清除筛选）；选项（选项配置）。<b>「公式编辑」页签已取消</b>，内置函数改由「插入函数」面板调用；「查看公式」「重算」按钮也已取消；F4–F7 插入括号的快捷键仍可用。</li>
        <li>左侧为项目结构树与常量框，右侧为公式辅助框、快捷操作行和工作区表格。分割条上有小箭头按钮可收起 / 展开（宽度会被记住）。<b>分类汇总不再是右侧常驻面板，改为弹窗</b>：在单元格里右键 →「分类汇总…」即可弹出（汇总开着也能继续编辑表格）。</li>
        <li><b>导航栏开关永远在（V4.4）</b>：工作区<b>左缘有一条常驻窄条</b>，上面就是导航栏开关——展开时显示 <code>◀</code>（收起导航），收起后显示 <code>▶</code>（展开导航）。<b>这条窄条在任何视图下都在</b>（包括单位工程汇总视图，那种视图会把公式辅助栏整条藏起来），所以导航收起后<b>随时能再打开</b>，不会再出现“窗口最大化后找不到导航栏”。Ribbon「编辑」组还有 <b>「导航栏」</b>按钮（可勾选，勾着＝显示导航栏），两种入口效果一样。</li>
        <li><b>「关于产品」页签（V3.7.2 新增入群反馈）</b>：有「使用说明 / 关于产品 / <b>入群反馈</b>」三个按钮。点「入群反馈」弹出 QQ 群卡片（群号 <b>763124073</b>），<b>群号自动复制到剪贴板</b>，也可一键尝试拉起 QQ 加群；加群可以反馈问题、提建议、获取最新版本。</li>
        <li><b>序号等列输入也居中（V3.7.3）</b>：序号 / 编号 / 单位 / 工程量默认居中的列，<b>双击进入输入时文字同样居中显示</b>（以前编辑框一律靠左，看着像没居中）。</li>
        <li><b>插入 / 添加行列可自定义数量（V3.7.3）</b>：插入行、添加计算式、添加列时都会先弹一个小对话框问<b>数量</b>（默认 1，<b>记住上次输入的值</b>，直接回车就是上次的数量）；一次添加多列时列名自动编号。最大行列数与 WPS 表格一致（1048576 行 × 16384 列）。</li>
        <li><b>默认就有一片可输入的空行区（V3.7.4）</b>：新建工程 / 新建分部时，表格自动预置 <b>15 行空计算式</b>（个数可在「选项配置 → 分部 → 默认计算式个数」调整），打开就能直接填，不用先按回车或点“添加计算式”造行。</li>
        <li><b>项目结构树行距收紧（V3.7.4）</b>：左侧导航的节点行高按名称字体实际高度显示，一屏能看到更多节点。</li>
        <li><b>单元格内换行（V3.7.5）</b>：编辑单元格时按 <b>Alt+Enter</b> 在光标处插入换行，单元格内<b>多行显示、行高自动撑高</b>（工程量 / 单位 / 不计 / 图纸列除外）；普通 Enter 仍是「确定并按设置移动光标」。</li>
        <li><b>图纸列与图纸预览（V3.7.5）</b>：「计算公式」后新增<b>「图纸」列</b>，专门给每行计算式留底对量——可<b>区域截图</b>（Ribbon「图纸截图」/ 右键「图纸（当前行）→ 截图选图纸」）、<b>选择图片文件</b>、<b>粘贴剪贴板图片</b>三种方式放图纸，格内显示缩略图；<b>工作区最右侧有「图纸预览」面板</b>，点哪一行就显示哪一行的图纸，点缩略图（或双击图纸格）放大查看：滚轮缩放、拖动平移、可打开原图文件、可另存。图纸随工程保存，Ctrl+Z 可撤销。</li>
        <li><b>截图工具条与形状（V3.7.6，V3.7.7 优化样式）</b>：拖出选区松开鼠标后，<b>选区上沿贴一条蓝色信息条</b>（尺寸 + 提示，顶部放不下时自动画进选区内部顶端），<b>按钮条贴在选区右下角</b>——可选<b>矩形 / 椭圆</b>形状（椭圆裁形四周透明）、<b>确认截图</b>（双击选区同样确认）、<b>重新选择</b>（点其他空白处也可重新框选）、<b>取消</b>退出截图；Esc 随时退出，右键取消。</li>
        <li><b>工具栏精简（V3.7.6）</b>：「插入 / 添加计算式」「插入明细」「插入 / 添加分部」「选择图纸」「注释标签」按钮从工具栏取消——新建节点、插入计算式（F9 保留）在<b>导航栏右键</b>完成，选图纸在<b>单元格右键「图纸」子菜单</b>完成，注释标签移到<b>单元格右键「注释标签」</b>。</li>
        <li><b>明细子目与节点链接（V3.7.6；V3.7.7 插入不再问链接）</b>：导航栏右键<b>「插入明细子目」</b>在当前节点下新建“明细1 / 明细2 …”节点（直接建好就能填，不再弹链接输入框）；个别节点确要挂链接时右键<b>「设置链接…」</b>可挂<b>网址或本地文件路径</b>，挂了链接的节点名后带 <code>[链]</code> 标记、悬停可看链接，右键<b>「打开链接」</b>用系统默认程序打开，链接随工程保存、复制节点会一起带上。</li>
        <li><b>默认列重排（V3.7.7）</b>：默认列从左到右为 <b>序号 / 清单编号 / 项目名称 / 计量单位 / 计算公式 / 工程量 / 图纸编号 / 图纸 / 备注 / 不计</b>（「编号」改名<b>清单编号</b>、「单位」改名<b>计量单位</b>，<b>「大样图来源」列取消</b>，工程量是计算结果列放在计算公式后面）。<b>老工程打开时自动按新顺序重排一次</b>，每列已调好的宽度原样保留；大样图来源里填过的内容仍在工程文件里不丢。</li>
        </ul>

        <h3 style="color:#2f5597;">三、项目结构与层级</h3>
        <ul>
        <li>导航栏只显示节点「名称」，不再单列显示层级文字；第一级固定是<b>单项工程</b>（默认“单项工程1”，不可删除），往下依次为<b>单位工程 / 分部工程 / 分项工程</b>，可继续往下加，超过四级沿用最后一级名称。内部层级关系照常保留（新建、升级、降级、汇总不受影响），鼠标悬停节点可看到该节点的层级名。</li>
        <li>工具栏「层级设置」可改名、增删层级（例如改成 标段 / 单位工程 / 分部 / 分项）；新建节点自动使用下一级名称，如“分部工程2”。</li>
        <li>树右键：新建单项工程 / 新建下一级 / 新建同级 / <b>插入明细子目（V3.7.6）</b> / <b>设置链接… / 打开链接 / 清除链接（V3.7.6）</b> / 重命名 / 上移 / 下移 / 升级 / 降级 / 删除 / <b>复制本节点 / 粘贴为下级节点 / 粘贴为同级节点</b> / 层级设置 / 工程信息。右键会先选中该节点，不可用的项变灰；删除后可用 Ctrl+Z 撤销。</li>
        <li><b>节点复制粘贴（V3.7.0）</b>：计算书、单项工程、单位工程、分部工程、分项工程<b>任意层级</b>都能自由复制。右键「复制本节点」把该节点连同<b>全部下级节点和数据行</b>一起复制；换到别的节点上右键「粘贴为下级节点」或「粘贴为同级节点」即可粘贴，重名会自动加序号（如“单位工程1(2)”），粘贴出来的节点 id 全新、互不影响；树里按 Ctrl+C / Ctrl+V 同样可以复制粘贴。</li>
        <li><b>用分部打新（V3.7.1）</b>：Ribbon「编辑」组的<b>「用分部打新」</b>以当前选中的节点为模板复制一份（连同全部下级和数据行），重名自动加序号；<b>打完新会自动切到新节点、表格跟着显示新内容</b>，状态栏会告诉你打出了多少条计算式、几个下级节点。树里没选中节点时，会以「表格当前所在的节点」为模板。</li>
        <li><b>分部打断（V3.7.4）</b>：把光标点到表格的某一行，右键选<b>「在此行打断分部」</b>（或 Ribbon「编辑」组的「分部打断」）——<b>本行起以下各行归入紧随其后的新分部</b>，新分部名称可改、重名自动加序号，打断后自动切到新分部继续填写；不用再去项目结构窗口新建节点、手动搬数据。可用 Ctrl+Z 撤销。</li>
        <li><b>撤销不再跳根目录（V3.7.1）</b>：在导航栏上做完操作后按 Ctrl+Z，<b>会回到操作前的那个节点</b>（以前会直接跳到根目录，还得重新一层层点回去）；Ctrl+Y 恢复时则回到操作后的新节点。</li>
        </ul>

        <h3 style="color:#2f5597;">四、项目选项与选项配置（V3.7.0 新增）</h3>
        <ul>
        <li><b>项目选项</b>（Ribbon「编辑」组）：填写 <b>工程名称 / 编制单位 / 编制人</b>，只读的<b>创建时间</b>自动带出；「数据配置」里可设 <b>工程量精度</b>（小数位数），并可 <b>设置 / 更改密码</b>（密码只存哈希、不存明文；以后打开这个工程会先要密码）。</li>
        <li><b>选项配置</b>（Ribbon「选项」组）：<b>回车键效果</b>（向下 / 向右）决定回车后光标走向；<b>显示配置</b>可调表格<b>字体大小</b>、并可<b>加宽括号</b>（显示时把 ( ) [ ] 换成全角，方便阅读，不改动数据）；<b>注释设置</b>可点「点击设置」改<b>注释颜色</b>（作用在备注列）和<b>变量自动值</b>（给变量预设默认取值）；<b>定时</b>设自动保存周期（分钟）；<b>分部</b>设新建分部时预置的<b>默认计算式个数</b>；<b>快速启动</b>可开「自动打开上次编辑工程」和「记住上次关闭窗口大小及位置」；<b>特殊符号</b>里可「编辑特殊字符」「编辑注释标签」。</li>
        <li><b>编辑辅助功能</b>共 11 个开关，可逐项开 / 关：<b>分部单位自动应用到计算式</b>（分部名以单位结尾，如“回填土 m3”，新建计算式自动带单位）、<b>* 号自动翻译为 ×</b>、<b>/ 号自动翻译为 ÷</b>、<b>+ 号自动翻译为 ＋</b>、<b>- 号自动翻译为 －</b>、<b>[] 自动翻译为 {}（兼容GBQ）</b>、<b>显示辅助计算书公式窗口</b>、<b>默认展开Ribbon菜单</b>、<b>粘贴时自动识别◇注释(GCL)</b>（◇ 后面的内容自动转进备注列）、<b>自动显示引用代码工程量注释</b>（备注里提到别的行编号时，鼠标停上去能看到被引用的工程量）、<b>分部按层级显示不同颜色</b>。</li>
        </ul>

        <h3 style="color:#2f5597;">五、表格录入与编辑</h3>
        <ul>
        <li><b>公式辅助框</b>：只在「计算公式」列生效。选中公式列单元格时公式同步显示在上方辅助框并着色；在表格里逐字输入会立即同步到辅助框，在辅助框输入也会实时更新到单元格和工程量。按 Ctrl+Enter 确认。</li>
        <li><b>单位与小数位</b>：单位列是下拉框（可滚动选择，也可直接输入自定义单位），内置 m、m2、m3、kg、t、个、块、套、处、台、组、根、樘、座、件、项、台班、延长米、千块等。工程量小数位按单位自动决定：m / m2 / m3 / kg 保留 2 位，t 保留 3 位，个 / 块 / 套 / 处 / 台 / 组 取整，其他单位默认 3 位；表格、打印、Excel 导出口径一致。</li>
        <li><b>复制 / 剪切 / 粘贴</b>：单击选中即可 Ctrl+C 复制（不必进编辑态），双击 / F2 才编辑。框选区域 Ctrl+C 复制为 TSV，可直接粘到 WPS / Excel；<b>复制 / 粘贴按表头当前显示顺序读写，拖动列换位后也不会错列</b>。整行（可多选）复制 / 剪切后，Ctrl+V 粘到任意位置会<b>插入行、原有数据顺延，不覆盖</b>；只框选部分单元格再剪切时，<b>仅清空这些单元格，不删除整行</b>；右键「粘贴」同时支持 WPS 表格、外部文件文本和本表复制 / 剪切的数据（含字体、颜色、对齐）；所有操作可 Ctrl+Z 撤销。在最后一行按<b>回车</b>自动追加新行；粘贴超出末尾也会自动加行。</li>
        <li><b>清除内容 / 删除</b>：选中单元格（可多选）后按 <b>Delete</b> 或右键「清除单元格内容」，只清空内容、保留行列结构，可撤销；整行 / 整列选中时按 Delete 才删除整行 / 整列，结构删除也保留在专门的右键菜单里。</li>
        <li><b>右键菜单</b>：单元格右键可插入行、<b>插入合计行（汇总到当前行，V5.1 改）</b>、<b>在此行打断分部</b>、清除内容、设置 / 清除打印区域、调整列宽行高、标记为不计、单元格对齐 / 字体 / 转半角；行号右键可插入 / 删除行、<b>插入合计行（汇总到当前行）</b>、<b>打断分部</b>、整行上色、本行对齐、冻结至本行；表头右键可添加 / 删除 / 重命名列（<b>V3.7.9 普通分部里改名可选「仅本分部」或「整个项目」</b>——明细表可以单独给列起名）、整列着色、整列对齐、冻结至本列；左上角角标右键可复制 / 粘贴 / 清除内容、删除全部数据、行列宽高开关、全表对齐、全选、取消冻结。</li>
        <li><b>明细子目每一格都能写公式（V5.1 新增）</b>：导航栏右键「插入明细子目」建出来的表，<b>清单编号 / 项目名称 / 计量单位 / 工程量 / 备注 / 自定义列，每一个格子都能写公式</b>（=1+1、=SUM(E2:E9) 之类），算出来的结果显示在格子里。清单编号这三列走<b>严格模式</b>：必须显式以 <code>=</code> 开头才算公式，所以 <code>A2-001</code>、<code>C30</code>、<code>M10砂浆</code> 这类编号 / 型号串<b>不会被误判</b>。工程量格可以直接写公式，也可以填数字；<b>没有计算公式的行不再报「空表达式」</b>，导入 / 粘贴进来的工程量也不会被清空。</li>
        <li><b>自由插入列（V5.1 新增）</b>：表头右键「<b>在左侧添加列 / 在右侧添加列</b>」——<b>新列真的插到你点的那个位置</b>（以前不管点哪儿，一律插到「工程量」后面）。只作用于当前这张表，其它计算书 / 明细表不受影响。<b>插列 / 删列后公式里的单元格地址自动跟着改</b>（在中间插一列，右边列的字母平移，<code>=E1*2</code> 自动改成 <code>=F1*2</code>），计算结果不变；引用了被删列的公式会变成 <code>#REF!</code> 并标红，不会悄悄指向隔壁的列算错数。</li>
        <li><b>合计行插到当前行（V5.1 改）</b>：以前「插入合计行」一律加在表格最后一行，现在<b>插在当前行（或选中区）的下面</b>，汇总「自上一个合计行（或表首）以来到当前行为止」的普通行（不计行不参与）；插几个合计行就分几段，各段各自小计。合计行不参与上级 XJ() 汇总与分类汇总，不会重复计数。</li>
        <li><b>快捷行内置常用函数（V5.1 新增）</b>：表格上方的快捷操作行里，「<b>行高自适应</b>」右边新增一排内置函数按钮——<b>求和 / 平均 / 最大 / 最小 / 计数 / 中位</b>。点一下就把函数模板插到光标处（光标停在括号里，直接填区域即可）；没选中可写公式的格子时，会自动落到当前行的「计算公式」列，不会点了没反应。</li>
        <li><b>在线自动更新（V5.2 新增）</b>：Ribbon「<b>关于产品 → 检查更新</b>」可随时手动检查有没有新版本；<b>选项配置 → 自动更新</b>里可设「<b>启动时自动检查更新</b>」（默认开，启动 8 秒后静默检查，不打扰干活）和「<b>有新版时自动下载</b>」（默认关，免得悄悄下 58MB）。查到新版会弹出更新窗口，显示版本号与更新内容，点「<b>下载并安装</b>」下载（带进度条），<b>下载完自动校验 SHA256</b>，通过后点「<b>重启并安装</b>」——程序退出、后台完成替换、自动重新打开，<b>文件名保持不变</b>（原来的快捷方式照样能用）。不想升级可点「<b>忽略此版本</b>」，那个版本以后就不再提示。更新源是 Gitee 上的公开发布页，<b>不联网也能正常用</b>（只是查不了更新）。</li>
        <li><b>填充颜色</b>：选中单元格或整行 / 整列后，点「格式」组「填充颜色」，选颜色和应用范围（整行 / 整列 / 仅选中单元格）。优先级为 单元格 &gt; 整行 &gt; 整列；「清除填充」按当前选择自动判断范围。颜色会带到打印、预览和 Excel。</li>
        <li><b>列宽 / 行高</b>：<b>默认自适应</b>——列宽按内容计算并铺满窗口，行高按内容撑高（长公式 / 长备注自动换行），无需手点。手动拖过列宽后自动列宽会关闭，可在左上角角标右键重新勾选「自动列宽 / 自动行高」恢复；把鼠标移到两列（或两行）表头之间的分隔线上<b>双击</b>可只自适应该列 / 该行。</li>
        <li><b>冻结窗格</b>：右键行号「冻结至本行」/ 列头「冻结至本列」，可同时冻结行列；<b>滚动时冻结线以上 / 以左的部分始终固定显示，以下 / 以右的部分随鼠标滚动</b>（V3.7.4 修复：以前编辑过单元格后冻结区会消失不再显示）；冻结区右键也能弹出单元格菜单，双击冻结区单元格仍可编辑；左上角右键「取消全部冻结」。设置随工程保存。</li>
        <li><b>撤销 / 恢复、查找</b>：Ctrl+Z 撤销、Ctrl+Y 恢复，逐字输入公式只算一步；Ctrl+F 打开查找，可按编号 / 项目名称 / 单位 / 部位 / 计算公式 / 备注或「全部字段」搜索，回车逐个定位到对应行。<b>V3.7.1</b>：在导航栏上做完操作后撤销，<b>会回到操作前的那个节点</b>，不会跳到根目录。</li>
        <li><b>拖动填充柄（自动序号，V3.7.1 修正；V4.1 支持自动加行）</b>：选中单元格后右下角有蓝色小方块，按住向下 / 向右拖动即自动填充序号（纯数字等差递增、尾号数字自动进位、汉字 / 公式循环复制）。拖动时的<b>虚线框正好罩住要填充的区域</b>（以前会宽出一格，看着像拉到旁边的单元格），目标区还铺了一层淡蓝底色，一眼能看出要填到哪里。<b>拖过表格最后一行</b>时虚框继续往下面延伸，松手后自动在末尾追加相应行数并填好数据（一次最多 500 行，Ctrl+Z 可撤销）。</li>
        <li><b>排序 / 筛选</b>：右键或工具栏「计算书编辑」可排序、筛选——先在窗口里选<b>筛选列</b>（选哪列就筛哪列，V3.5 修复）再选条件（等于 / 包含 / 数字比较 / 正则 / 按填充颜色等），只隐藏不删数据、刷新后保持、编辑数据后立即重算；比较时自动统一全 / 半角与空格（V3.6），例如 <code>Ａ－００１</code> 可用 <code>A-001</code> 筛到；内容留空或正则写错会明确提示。<b>取消筛选</b>有三个入口：筛选窗口内点「清除筛选」、工具栏「清除筛选」、右键「清除筛选」，点后立即恢复显示全部行。</li>
        <li><b>选区统计与缩放</b>：单选 / 多选「工程量」列的数据，状态栏右下角实时显示 <code>求和=… 平均值=… 计数=…</code>（WPS 式，取代原来的固定小计）；多选 / 全选后普通左键点某格会恢复为只选这一格（V3.6），统计只算真正选中的格子。在表格上按住 <b>Ctrl + 鼠标滚轮</b> 可放大 / 缩小单元格显示（字号与手动行高列宽同比例，6–24 号字），不按 Ctrl 时滚轮照常滚动。</li>
        <li><b>默认列与列宽（V3.6；V3.7.9 调整为 9 列）</b>：默认列顺序为 序号 / 清单编号 / 项目名称 / 计量单位 / 工程量 / 计算公式 / 备注 / <b>图纸</b> / 不计（V3.7.9 起「图纸编号」列从默认列取消——老工程打开时自动迁移一次，<code>图纸编号</code> 数据不丢，需要时表头右键可自己加回）。列宽默认固定，新增列或刷新表格不会打乱已调好的宽度；表头右键可增删 / 重命名列、设置列宽。<b>序号 / 清单编号 / 计量单位 / 工程量以及新增列默认居中对齐</b>，仍可右键单独改对齐；老工程打开时列序自动迁移一次（之后自己拖动的列序不会被覆盖）。</li>
        <li><b>图纸留底（V3.7.5）</b>：右键「图纸」列 →「图纸（当前行）」可截图 / 选图 / 粘贴图片 / 放大 / 另存 / 清除；Ribbon 有<b>「图纸」组</b>（图纸截图 / 图纸预览开关，「选择图纸」按钮 V3.7.6 起取消，改在单元格右键「图纸」子菜单里）。双击图纸格：有图放大、无图直接进入截图。截图时主窗口自动最小化、选完自动恢复。图纸数据存进工程文件，换电脑打开也在。</li>
        </ul>

        <h3 style="color:#2f5597;">六、公式与函数</h3>
        <ul>
        <li><b>基本运算</b>：+ - * / 与 × ÷ 均可，幂用 ^，如 <code>2^3</code>、<code>4×9.6×0.1</code>；支持上标 ² ³ 直接当乘方，如 <code>3³=27</code>。</li>
        <li><b>注释</b>：公式中的汉字、<code>[方括号]</code>、<code>{花括号}</code>内容自动忽略，如 <code>4×9.6[柱基预埋]</code> 只计算 4×9.6；方括号常用于写备注。</li>
        <li><b>常量</b>：@加名称，如 <code>@层高=3.6</code>。左下常量框为「常量代码 / 值 / 说明」三列，双击即可修改，不写 @ 会自动补上。常量全部自定义；需要钢筋单重时点「▾」→「插入常用钢筋单重（14 条模板）」，插入后可随意改删。公式里写 <code>@层高×4</code>、<code>@Φ8×12</code> 即可参与计算；引用未定义的常量，该行红色提示“未定义的常量：@xxx”。</li>
        <li><b>函数</b>：ceil 向上取整、floor 向下取整、sqr 平方、<b>cube 立方（V3.7.4 取代幂运算 power，幂可直接写 2^3）</b>、sqrt 开平方、round 四舍五入、<b>π 圆周率（在面板「常量」组，V3.7.4 起位于面板最上方）</b>、radians 角度转弧度、du 弧度转角度、abs 绝对值、max、min、sum、<b>avg 平均值</b>、sin、cos、tan。点「插入函数」弹出函数面板，点函数名即插入 <code>函数名()</code>，光标停在括号内，每个函数都有写法提示。<b>快捷行上还有一排内置常用函数</b>（V5.1，在「行高自适应」右边）：求和 / 平均 / 最大 / 最小 / 计数 / 中位，点一下直接插模板。</li>
        <li><b>区间聚合函数（V5.1 新增）</b>：<code>SUM</code> / <code>AVERAGE</code>(<code>AVG</code>) / <code>MAX</code> / <code>MIN</code> / <code>COUNT</code> / <code>MEDIAN</code> / <code>STDEV</code> 全部支持<b>矩形区域</b>——<code>=SUM(E2:E9)</code>、<code>=AVERAGE(E2:E9)</code>、<code>=MAX(E2:E9)</code>（以前只有 SUM 能写区域，求平均根本没法写）。平均值<b>跳过空白格</b>，和 WPS 一致。</li>
        <li><b>台体快捷公式（V3.7.3）</b>：「插入函数」面板新增<b>台体公式</b>分组——四棱台 frustum4(下底长,下底宽,上底长,上底宽,高)、三棱台 frustum3(下三边,上三边,高)、圆台 frustum_c(下口半径,上口半径,高)、空心圆台 frustum_ring(外下,外上,内下,内上,高)。插入的模板自带 <code>[中文说明]</code> 注释（不参与计算），按位替换示例数字即可，参数含义一眼可见。</li>
        <li><b>括号快捷键</b>：F4 公式前插入 <code>()</code>、F5 插入点插入 <code>()</code>、F6 插入点插入 <code>[]</code>、F7 末尾追加 <code>[]</code>；在单元格里直接打字时也生效。</li>
        <li><b>特殊写法</b>：度分秒如 34°56′30″ 可直接计算；<code>√9=3</code>、<code>√(3+4)</code>、<code>2×√9</code> 均可；写在公式开头的钢筋规格（如 <code>Φ8@200 4×5</code>=20）不参与计算，旧写法 Φ² / Φ³ / Φ⁴ 仍兼容。<b>钢筋等级符号</b>请点「特殊符号」：面板里用 <b>TssdEng（探索者）字体的国标制图符号</b>（一级 HPB300 / 二级 HRB335 / 三级 HRB400 / 四级 HRB500），点击即插入公式；这些符号需 TssdEng 字体显示（软件已随包附带），本机没有该字体时该组会自动隐藏。</li>
        <li><b>单元格引用与合计行（V3.7.9）</b>：公式里可以用 <code>A行号</code> 引用<b>本分部</b>内其他行的工程量——如 <code>A12*0.35</code>（第 12 行工程量×0.35）、<code>SUM(A1:A10)</code>（第 1～10 行求和）；引用上下的行都能算对。右键菜单<b>「插入合计行」</b>在本分部末尾加一行合计，工程量自动汇总自上一个合计行以来的普通行（合计行加粗、不可手改、不参与上级汇总和报表分类汇总，不会重复计数）。引用只在本分部内有效；删行改行后重算会自动更新。</li>
        <li><b>任意单元格之间运算（V3.9；V3.9.1 改进）</b>：公式里可以写<b>列字母 + 行号</b>的二维地址，<b>跨列、跨行随便算</b>——如 <code>A2*B3</code>、<code>A1*A2*0.35</code>、<code>SUM(B1:B10)</code>（跨列矩形区间 <code>SUM(A1:C5)</code> 也支持）。列字母（默认：工程量=A、构件数量=B、计算公式=C、备注=D，自定义列依次 E、F…）在<b>表头上方的字母标尺</b>（V3.9.2）里直接可见，点击字母可选中整列；鼠标悬停表头或选中单元格也可在提示 / 状态栏看到；行号是<b>本分部内</b>的行号。序号 / 清单编号 / 项目名称 / 计量单位 / 图纸 / 不计 是标识列，不参与引用。<b>公式也不只写在「计算公式」列</b>：备注列和自定义列都能写公式（以 <code>=</code> 开头，或内容里带单元格地址），算出的结果显示在格子里（悬停可看原公式），并能被别的格引用；<b>普通数字格（如构件数量填 6）同样能被引用</b>，不再当成 0。底部<b>公式辅助输入框</b>跟着联动；工程量列是结果列，不能直接写公式。<b>WPS 式点选引用（V3.9.1）</b>：单元格编辑中点别的格子会把地址插到光标处，<b>Shift + 点击</b>插入 <code>SUM(区间)</code>，边点边出结果。新建明细子目时该表会<b>自动加一列「构件数量」</b>（默认 9 列不变，已有分部不受影响）。</li>
        <li><b>汇总与配色</b>：每个分部自动「小计」（XJ 子分部汇总函数已取消，旧工程中的 XJ() 公式仍可正常计算）。公式列与辅助框用同一套配色：数字红、运算符黑、<code>[备注]</code>深绿、汉字淡绿、@常量紫、上标蓝，便于核对。</li>
        </ul>

        <h3 style="color:#2f5597;">七、打印与导出</h3>
        <ul>
        <li><b>打印 / 预览</b>：Ctrl+P 调出系统打印对话框，可选打印机、份数、页码范围，也可选“Microsoft Print to PDF”存成 PDF。「打印预览」按纸张实际比例分页显示，鼠标拖动页面上的蓝色虚线即可调整页边距，上方数值框同步更新；预览与实际打印的分页完全一致，<b>每页都会重复报表标题和表头行</b>。<b>V3.7.2 修复</b>：改用手动逐行分页（逐行测高、按页高装箱）——以前行落在页边界上会被从中间切开，长计算式印不全；现在<b>整行永远完整地待在同一页</b>，放不下就整行挪到下一页，实在高过一页的行会先自动缩字号，仍超页才拆成续页。</li>
        <li><b>长计算式不再被切一半（V3.7.1）</b>：计算式很长、在单元格里换行后高过整页时，打印会自动把<b>该行字号缩小</b>，保证<b>整行完整印在一页里</b>（以前是从页中间断开，看不全后半截）。缩过字号的行数会在打印完成后的状态栏提示。</li>
        <li><b>页面设置</b>：可设表头标题、页眉、<b>页脚左 / 中 / 右三栏</b>（一般放编制人、复核人、日期等签字信息）、<b>页脚字体与字号</b>（系统字库；字号默认 9pt，与计算书表格字号相同）、上 / 下 / 左 / 右页边距、纸张方向、纸张大小（下拉列出系统打印机支持的纸型，选“自定义”可填宽高 mm）、水平 / 垂直对齐、<b>打印页码范围</b>（全部页 / 指定起止页）。打印和预览每页底部自动显示「第 X 页，共 Y 页」，无需手动填页码。<b>V3.7.11</b>：页脚以前用“点字号”绘制，打印机高分辨率再叠加缩放，页码会被放大十几倍（字特别大），现改为按像素换算，<b>预览与实际打印完全一致</b>。</li>
        <li><b>打印页码范围（V3.8 完善）</b>：系统打印窗口里的「页码范围」<b>真的生效</b>——以前手动逐页绘制时打印引擎不认这个范围（设成 1-1 照样整本全打），现在只打印范围内的页，页脚页码仍显示全文页号；<b>页面设置里的范围会预填到系统打印窗口</b>（打开就能看到，也能临时改），两处都设了时取交集，<b>互相矛盾时以系统打印窗口的选择为准</b>并在状态栏提示；打印完成后状态栏会说明本次打了第几页到第几页。「查看报表 → 打印预览」里的打印按钮也换成我们自己的打印窗口，同样支持页码范围。</li>
        <li><b>打印区域</b>：在表格里框选单元格后<b>右键 →「设置打印区域」</b>，报表只输出选中的行列，小计也只算选中行；右键「清除打印区域」恢复打印整张计算书。快捷操作行的「打印选中区域」也可直接使用。</li>
        <li><b>查看报表（V3.7.0；V3.7.9 增加分类汇总；V3.7.10 修正则口径）</b>：点「数据导出」页签或 Ribbon 的<b>「查看报表」</b>，弹出<b>表格化的工程量报表</b>：左边是计算书 / 单位 / 分部 / 分项的层级树，右边是编号、项目名称、单位、工程量、计算公式、图纸编号、备注，每个节点后面带合计，整体还有总计。<b>先在这里核对数据，确认没问题再打印或导出</b>，不用一进来就跳到打印预览。窗口底部可直接「刷新 / 打印 / 导出表格 / 页面设置」。<b>分类汇总（V3.7.9）</b>：顶部选「按清单编号 / 项目名称 / 计量单位 / 备注 / 图纸编号 / 自定义列」分组，每组小计工程量与条数，<b>双击分组行可看该组明细</b>；点<b>「打印预览…」</b>把结果按页面设置的纸张分页打印预览（预览窗与报表窗口同尺寸、按钮全中文）。<b>V3.7.11</b>：分类选「不汇总」时<b>也能预览</b>了——预览的是当前范围（计算书 × 层级）的<b>报表明细</b>，带分部小计与总计（以前不汇总点预览只会弹「没有选择分类汇总列」）。<br><b>分类汇总的正则（V3.7.10，与表格右键「筛选」完全同一口径）</b>：在<b>「正则列」</b>上做匹配，<b>命中的行才参与汇总、不命中的直接排除</b>（不再堆进「(未匹配)」组）；正则列默认跟随分类列，也可以单独指定（如按清单编号筛、按项目名称分组）；留空则按分类列的值相同归组。需要「按匹配内容归组」时把「方式」改成<b>「按正则提取分组名」</b>。<b>没填任何内容的空行不参与汇总</b>。</li>
        <li><b>报表范围可选（V3.7.1）</b>：查看报表窗口顶部多了两个下拉——<b>「计算书」</b>选看哪一本（全部计算书 / 指定计算书），<b>「层级」</b>选看哪一层（全部层级 / 只看「单位工程」层 / 只看「分部工程」层…）。选某一层时按层汇总，每个节点列出「本级 N 条 / 含下级 M 条」和工程量合计，一眼看清各层汇总。窗口<b>打开时自动放大到编辑区大小</b>，不用缩在角落里看；<b>所有列（含项目名称列）都能拖动改宽度</b>，每个单元格加了<b>浅灰虚线框</b>，行列边界清楚不费劲。</li>
        <li><b>导出</b>：Ribbon「导出表格」生成 .xlsx（WPS / Excel 都能打开），包含各计算书与常量表；页面设置中的页脚三栏和自动页码也会写入导出文件。</li>
        </ul>

        <h3 style="color:#2f5597;">八、分类汇总</h3>
        <ul>
        <li><b>分类汇总改为弹窗（V3.7.0）</b>：不再常驻右侧，<b>在单元格里右键 →「分类汇总…」</b>即可弹出（Ribbon「数据汇总」按钮同样可以调出）。弹窗是非模态的，汇总开着也能继续编辑表格，关掉再开数据还在。<b>V4.1 新增范围「仅当前单位工程的下一级（排除明细表）」</b>：选中单位工程节点或其下级表后勾选，只汇总它的直接下级计算书，更深层明细表不参与，分组仍按窗口上方设定的列名；查看报表的分类汇总也用同一口径。<b>V4.2</b>：直接选中单位工程节点时，右侧工作区本身就显示这张汇总表（第一列自动序号），顶部可切换汇总方式，并可导出表格 / 复制 / 打印预览 / 打印；切回分部节点恢复可编辑工作表。</li>
        <li>弹窗里可按 <b>编号 / 项目名称 / 部位 / 分部 / 单位</b> 把计算数据分类合计，同名同单位的多行自动累加；勾「仅当前分部（含下级）」只统计左侧选中分部，点「刷新」重算，「导出」存 Excel，「复制」可直接贴到 WPS。</li>
        <li>点「多条件…」可用多字段分组（如「部位 + 单位」组合）和多条筛选（字段 + 包含 / 不包含 / 等于 / 不等于 / 为空 / 不为空 + 关键词），条件之间可选满足全部（AND）或满足任一（OR）；点「单条件」切回。<b>V4.3</b>：单位工程工作区的那张汇总表也支持同一套多条件（还能选自定义列做分组）；汇总窗口顶部新增<b>「最大化 / 还原」与「返回主窗口」</b>按钮，系统标题栏也补上最小化 / 最大化键，窗口被最大化后照样能一键回到主界面（左侧导航与 Ribbon 恢复可用）；「查看报表」窗口同样补了这套控制。</li>
        <li><b>排序：分组里带「分部」时，分部顺着下来（V5.0）</b>：只要分组字段里勾了「分部」，汇总结果就<b>先按分部在树里的先后排列</b>（1罐基 → 2火车卸车泵棚 → 3防火堤隔堤），<b>同一分部的组连成一整块</b>，块内再按其余字段（编号等）自然序排；没有「分部」维度时才维持按合计金额降序。以前一律按金额降序，同一分部被拆得到处都是，看着「分部的汇总量是乱的」。</li>
        <li>汇总表单元格可多选并按 Ctrl+C 复制；所有列宽均可直接拖动（含项目名称列）并被记住，表头 / 角标 / 单元格右键可设列宽、行高、自适应、复制整表、导出。</li>
        </ul>

        <h3 style="color:#2f5597;">九、其他功能与快捷键</h3>
        <ul>
        <li><b>自动保存与备份</b>：「计算书」组「选项配置」里可设自动保存开关、间隔（1–120 分钟）和备份目录；<b>默认备份目录为 <code>D:\手算工程量计算书\bak</code></b>（不再跟随工程文件目录），软件启动时会检查并自动创建该文件夹，创建失败会提示你手动指定；到点时若工程有改动会写回主文件，并在备份目录生成带时间戳的副本。</li>
        <li><b>工程文件</b>：保存为 <code>.gcls</code>（内容仍是 JSON 文本，便于排查），包含所有计算书、分部结构、公式、备注、常量、列定义、填充色与页面设置；旧版 .json 工程也能打开。<b>软件启动不再自动打开上次的工程</b>（每次都是空白工程，保护隐私、避免误改），需要时请用「打开」或从「最近打开」选择；双击 <code>.gcls</code> 文件仍可直接打开对应工程。</li>
        <li><b>常用快捷键</b>：Ctrl+N 新建、Ctrl+O 打开、Ctrl+S 保存、Ctrl+P 打印、Ctrl+F 查找、Ctrl+C / X / V 复制 / 剪切 / 粘贴（整行复制粘贴时插入行、不覆盖数据）、Delete 清除单元格内容、Insert 插入行、末行回车自动加行、Ctrl+Z / Ctrl+Y 撤销 / 恢复、F4–F7 插入括号、Ctrl+Enter 确认公式。</li>
        <li><b>行 / 列高亮</b>：表格上方快捷操作行的「选中行高亮」「选中列高亮」两个开关——当前行、当前列加同色淡蓝底纹，可同时开（交叉处稍深）；只加底纹，不影响框选、删除与粘贴。</li>
        <li><b>表格字体</b>：功能区「计算书编辑 → 格式 → 表格字体」，字体类型来自电脑系统字库（宋体、黑体、仿宋、楷体等），字号 6–24；确定后表格行高 / 列宽按新字体自动重排，设置会记住，下次启动自动恢复。</li>
        </ul>
        """

    # ---------------- 树 / 表 ----------------
    def refresh_tree(self):
        self._loading = True
        self.tree.clear()
        proj = self.project
        # V3.7.0：分部按层级显示不同颜色（选项配置 → 编辑辅助功能）
        level_colors = self.opt('level_colors', True)
        palette = ['#1f3864', '#1f6f4a', '#9c4a1a', '#5b2a86', '#7a5c00', '#215b6b']

        def add(sec, parent_item, is_book=False, depth=0):
            it = QTreeWidgetItem([sec.name])
            it.setData(0, Qt.UserRole, sec.id)
            it.setData(0, Qt.UserRole + 1, 'book' if is_book else 'section')
            it.setExpanded(sec.expanded)
            tip = '%s（%s）' % (sec.name, proj.level_of(sec))
            label = ('▣ ' + sec.name) if is_book else sec.name
            if getattr(sec, 'link', ''):          # V3.7.6：节点挂了链接
                label += ' [链]'
                tip += '\n链接：%s（右键可打开 / 修改）' % sec.link
            it.setText(0, label)
            it.setToolTip(0, tip)
            if level_colors:
                it.setForeground(0, QBrush(QColor(palette[depth % len(palette)])))
            if parent_item:
                parent_item.addChild(it)
            else:
                self.tree.addTopLevelItem(it)
            for c in sec.children:
                add(c, it, depth=depth + 1)
            return it

        # 顶级显示所有单项工程
        first_item = None
        for book in proj.books:
            bi = add(book, None, is_book=True, depth=0)
            if first_item is None:
                first_item = bi
        # 恢复当前选中项（按 id 找回）
        target = self._find_tree_item(self.current_section.id) if getattr(self, 'current_section', None) else None
        if target is None:
            target = first_item
            if proj.books:
                self.current_section = proj.books[0]
        if target is not None:
            p = target.parent()
            while p is not None:
                p.setExpanded(True)
                p = p.parent()
            self.tree.setCurrentItem(target)
        self.update_constants_display()
        self._loading = False

    def update_constants_display(self):
        """常量框：三列（常量代码 | 值 | 说明），双击即可就地修改。"""
        self.const_list.set_constants(self.project.constants or {},
                                      getattr(self.project, 'constant_notes', None))

    def _find_tree_item(self, sid, parent=None):
        """在树中按 id 查找 QTreeWidgetItem。"""
        def walk(item):
            for i in range(item.childCount()):
                ch = item.child(i)
                if ch.data(0, Qt.UserRole) == sid:
                    return ch
                r = walk(ch)
                if r:
                    return r
            return None
        if parent is None:
            for i in range(self.tree.topLevelItemCount()):
                top = self.tree.topLevelItem(i)
                if top.data(0, Qt.UserRole) == sid:
                    return top
                r = walk(top)
                if r:
                    return r
            return None
        return walk(parent)

    def find_section(self, sid, sec=None):
        """跨所有计算书按 id 查找分部。"""
        if sec is not None:
            roots = [sec]
        elif sid:
            roots = self.project.books
        else:
            roots = self.project.books
        for root in roots:
            for s in root.iter_self_and_desc():
                if s.id == sid:
                    return s
        return None

    def on_tree_select(self, current, previous):
        if self._loading or current is None:
            return
        sid = current.data(0, Qt.UserRole)
        sec = self.find_section(sid)
        if sec:
            self.current_section = sec
            self.refresh_table()

    def row_precision(self, row):
        """每行工程量的小数位：由单位决定（m/m2/kg→2、t→3、计件→0）。"""
        return precision_for_unit(getattr(row, 'unit', ''), self.precision)

    def cell_text_for(self, row, key):
        """按列 key 取单元格显示文本。

        V3.9：备注列 / 自定义列里写了公式时，这里显示算出来的数值
        （与报表预览、Excel 导出同一口径）。
        """
        return cell_display_text(row, key, self.row_precision(row))

    # ---------------- V3.9：单元格地址（列字母 + 行号） ----------------

    def _cols(self):
        """当前分部实际显示的列（项目列 + 该分部自己的附加列）。"""
        return self.project.effective_columns(getattr(self, 'current_section', None))

    def _col_store(self, cd):
        """列定义 cd 所属的真实列表：项目列或当前分部的附加列。"""
        sec = getattr(self, 'current_section', None)
        for c in (getattr(sec, 'extra_columns', None) or []):
            if c is cd:
                return sec.extra_columns
        return self.project.columns

    def calc_letters(self):
        """列 key → 单元格地址字母（V3.10：按物理列 A/B/C…，每列都有）。"""
        return column_letters(self._cols())

    def calc_keys(self):
        """所有有地址的列 key（含标识列——它们能被引用，但不能写公式）。"""
        return set(k for k, v in self.calc_letters().items() if v)

    def _is_detail_section(self, sec=None):
        """该分部是不是「明细子目」（V5.1：明细表每一格都能写公式）。"""
        if sec is None:
            sec = getattr(self, 'current_section', None)
        return bool(getattr(sec, 'is_detail', False))

    def _col_is_formula_cell(self, key):
        """该列能否写公式。

        普通分部：工程量结果列与标识列（清单编号 / 项目名称 / 计量单位）
        都不行，其余列（计算公式 / 备注 / 自定义列）可以。

        V5.1 明细子目：每一格都能写公式——标识列与工程量列都放开。
        标识列另走「严格模式」：必须显式以 = 开头才算公式，
        「A2-001」「C30」这类编号 / 型号串不会被误判。
        """
        if not key:
            return False
        if self._is_detail_section():
            return key in self.calc_keys()
        if key == 'value' or key in NON_CALC_COLUMNS:
            return False
        return key in self.calc_keys()

    def cell_address(self, row_i, col_i):
        """单元格地址（如 A2）；不是可计算列或行越界时返回空串。"""
        try:
            key = self.col_key(col_i)
            letter = self.calc_letters().get(key, '')
            if not letter or row_i < 0:
                return ''
            return '%s%d' % (letter, row_i + 1)
        except Exception:
            return ''

    def row_fill_for(self, row_obj, col_def):
        """单元格实际底色：单元格 > 整行 > 整列（空串表示无填充）。"""
        key = col_def['key']
        if row_obj is not None:
            cell = (getattr(row_obj, 'cell_fill', None) or {}).get(key)
            if cell:
                return cell
            if getattr(row_obj, 'fill', ''):
                return row_obj.fill
        return col_def.get('fill', '') or ''

    def refresh_table(self):
        self._loading = True
        sec = self.current_section
        cols = self._cols()
        self.table.setColumnCount(len(cols))
        # V3.7.9：表头显示「分部级列名覆盖」——明细表可单独给列起名
        # V3.9.1：表头只显示列名，不再把 A/B/C 字母拼在标题前面；
        #         地址改由表头悬浮提示与状态栏给出（V3.9 用户反馈：默认列前面
        #         加字母看着别扭）。
        letters = self.calc_letters()
        head_labels = [self._col_display_title(c) for c in cols]
        self.table.setHorizontalHeaderLabels(head_labels)
        for j, cd in enumerate(cols):
            hi = self.table.horizontalHeaderItem(j)
            if hi is None:
                continue
            tips = []
            if cd['key'] == 'unit':
                tips.append('双击（或选中后再点一下）弹出常用单位下拉框，可直接选择\n'
                            'm/m2/m3/kg 保留2位、t 保留3位、个/块/套/处/台/组 取整')
            # V3.9.1：地址只放在悬浮提示里，标题保持干净的中文列名
            letter = letters.get(cd['key'], '')
            if letter:
                tips.append('本列单元格地址：%s1、%s2 …（行号为本分部内的行号）\n'
                            '公式里可直接引用其它单元格，例如 %s2*%s3'
                            % (letter, letter, letter, letter))
            if tips:
                hi.setToolTip('\n\n'.join(tips))
        # 应用列宽（默认比例）。setSectionsMovable 下按逻辑索引设置宽度
        hh = self.table.horizontalHeader()
        for j, cd in enumerate(cols):
            w = int(cd.get('width', 100))
            # 逻辑列 j 对应的视觉段：用 setColumnWidth 作用于逻辑列
            self.table.setColumnWidth(j, w)
        self.table.setRowCount(max(len(sec.rows), 1))
        for i in range(self.table.rowCount()):
            for j, cd in enumerate(cols):
                key = cd['key']
                if i < len(sec.rows):
                    row = sec.rows[i]
                    val = self.cell_text_for(row, key)
                    if key == 'no_count':
                        it = QTableWidgetItem()
                        it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsUserCheckable | Qt.ItemIsSelectable)
                        it.setCheckState(Qt.Checked if row.no_count else Qt.Unchecked)
                        it.setTextAlignment(Qt.AlignCenter | Qt.AlignVCenter)
                    else:
                        it = QTableWidgetItem(val)
                        # V3.4：编号 / 单位 / 工程量 默认居中；V3.6.1 起序号列、以及
                        # 新增的自定义列（列定义 align=center）也默认居中对齐。
                        # 用户手动设置的 row.cell_align 在 _apply_item_align 里优先覆盖。
                        if key in ('seq', 'code', 'unit', 'value', 'img') or cd.get('align') == 'center':
                            it.setTextAlignment(Qt.AlignCenter | Qt.AlignVCenter)
                        if key == 'img':
                            d = getattr(row, 'img', None)
                            it.setToolTip(
                                ('双击放大查看\n' if d else '右键可截图 / 选图 / 粘贴图纸\n') +
                                (str(d.get('path')) if d and d.get('path') else
                                 ('图纸添加于 %s' % d.get('t', '') if d else '')))
                        if row.error and key in ('formula', 'value'):
                            it.setForeground(QColor('C00000'))
                            it.setToolTip(row.error)
                        # V5.1：明细子目里工程量格另有内容时，计算公式不生效，
                        # 提示里说清楚（别让用户以为公式没算）
                        if key == 'formula' and \
                                str(getattr(row, 'value_text', '') or '').strip():
                            it.setToolTip('本行「工程量」格另有内容（%s），'
                                          '工程量以工程量格为准；清空工程量格后'
                                          '本公式才会生效。'
                                          % str(getattr(row, 'value_text', '')))
                        self._apply_item_font(it, row, key)
                        self._apply_item_align(it, row, key)
                        # V3.7.9：合计行 名称/工程量 加粗显示
                        if getattr(row, 'total_row', False) and key in ('name', 'value'):
                            f = it.font()
                            f.setBold(True)
                            it.setFont(f)
                        # V3.7.0：注释颜色（选项配置 → 注释设置）作用到备注列
                        if key == 'remark':
                            it.setForeground(QColor(self.opt('note_color', '#008000')))
                            tip = self._ref_code_tip(row, sec)
                            if tip:
                                it.setToolTip(tip)
                        # V3.9：备注列 / 自定义列里的公式出错 → 标红
                        cerr = ((getattr(row, 'cell_calc', None) or {}).get(key)
                                or {}).get('error')
                        if cerr and key not in ('formula', 'value'):
                            it.setForeground(QColor('C00000'))
                            it.setToolTip(cerr)
                        elif key in letters and key not in ('value', 'formula'):
                            # 算出来的格：提示里给出原公式，方便核对
                            src = cell_source_text(row, key)
                            if src and src != val:
                                it.setToolTip('公式：%s' % src)
                    bg = self.row_fill_for(row, cd)
                    if bg:
                        it.setBackground(QBrush(QColor(bg)))
                else:
                    it = QTableWidgetItem()
                    if key == 'no_count':
                        it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsUserCheckable | Qt.ItemIsSelectable)
                        it.setCheckState(Qt.Unchecked)
                    elif key in ('seq', 'code', 'unit', 'value') or cd.get('align') == 'center':
                        it.setTextAlignment(Qt.AlignCenter | Qt.AlignVCenter)
                    if cd.get('fill'):
                        it.setBackground(QBrush(QColor(cd['fill'])))
                self.table.setItem(i, j, it)
            self.table.setRowHeight(i, 34)
        self._apply_row_height_mode()
        # V3.7.5：图纸格 / 带换行符的格按内容撑高行（自动行高模式 sizeHint 已算，这里兜底）
        self._apply_special_row_heights()
        # 列宽：默认按内容自适应并铺满窗口（用户手动拖过列宽后自动关闭）
        self._auto_size_columns()
        # 记住界面上当前各行的真实高度，打印时按同一行高输出
        heights = {}
        for i, row in enumerate(sec.rows):
            if i < self.table.rowCount():
                heights[id(row)] = self.table.rowHeight(i)
        self._row_height_cache = heights
        vals = list(heights.values())
        self._row_height_default = (max(set(vals), key=vals.count) if vals else 34)
        self._loading = False
        self._apply_filter()          # 筛选生效时保持隐藏状态
        # 冻结窗格（V3.2）：跟随工程保存的冻结行列数，重建镜像（含行列数变化的收敛）
        if getattr(self, 'frozen', None) is not None:
            self.frozen.set_freeze(int(getattr(self.project, 'freeze_rows', 0) or 0),
                                   int(getattr(self.project, 'freeze_cols', 0) or 0))
        # V3.7.4：角标右键菜单惰性接线（角标按钮可能此刻才被 Qt 创建出来）
        if getattr(self, 'table', None) is not None:
            self._ensure_corner_menu()
        if self._unit_summary_active():
            # V4.2：单位工程节点的工作区直接显示下级汇总表（只读，自动序号）
            self.table.hide()
            if getattr(self, 'letter_bar', None) is not None:
                self.letter_bar.hide()
            if getattr(self, 'formula_dock', None) is not None:
                self.formula_dock.hide()
            if getattr(self, 'unit_summary', None) is not None:
                self.unit_summary.show()
                self.unit_summary.refresh()
            self.lbl_status.setText('%s：单位工程汇总（按%s，仅直接下级，明细表除外）'
                                    % (sec.name, self.unit_summary.group_label()))
        else:
            if getattr(self, 'unit_summary', None) is not None:
                self.unit_summary.hide()
            self.table.show()
            if getattr(self, 'letter_bar', None) is not None:
                self.letter_bar.show()
            if getattr(self, 'formula_dock', None) is not None:
                self.formula_dock.show()
            self.lbl_status.setText('%s：%d 行' % (sec.name, len(sec.rows)))
        self.update_selection_stats()
        self.schedule_summary_refresh()

    def _unit_summary_active(self):
        """当前选中的是不是「单位工程」节点（它的工作区显示汇总表）。"""
        sec = getattr(self, 'current_section', None)
        if sec is None or getattr(self, 'unit_summary', None) is None:
            return False
        return unit_level_section(sec) is sec

    def col_key(self, col):
        """逻辑列索引 -> 列 key。

        item.column() / currentColumn() / QModelIndex.column() 返回的都是模型逻辑列；
        表头拖动只改变视觉顺序，不改变 item 的逻辑列，故此处直接按逻辑列取值。
        """
        cols = self._cols()
        if 0 <= col < len(cols):
            return cols[col]['key']
        return ''

    def visual_col_order(self):
        """按表头当前显示（视觉）顺序返回逻辑列索引列表。

        用户拖动表头移动列后，模型逻辑列不变、视觉顺序变化。复制到剪贴板
        和从剪贴板粘贴必须统一按视觉顺序读写，否则移动列之后会出现错列。
        """
        hh = self.table.horizontalHeader()
        order = []
        for v in range(self.table.columnCount()):
            logical = hh.logicalIndex(v)
            if logical < 0 or hh.isSectionHidden(logical):
                continue
            order.append(logical)
        return order

    def sort_cols_visual(self, col_iter):
        """把一组逻辑列索引按当前表头视觉顺序排序（去重）。"""
        hh = self.table.horizontalHeader()
        def key(c):
            vi = hh.visualIndex(c) if 0 <= c < self.table.columnCount() else -1
            return (vi if vi >= 0 else 10 ** 6, c)
        return sorted(set(col_iter), key=key)

    def cell_value(self, row, col):
        item = self.table.item(row, col)
        return item.text() if item else ''

    def set_cell_value(self, row, col, value):
        item = self.table.item(row, col)
        if item is None:
            item = QTableWidgetItem('')
            # V3.7.3：新建 item 时应用列默认对齐（序号/编号/单位/工程量/居中自定义列），
            # 避免填充、粘贴等路径新建的格一律靠左
            cd = self._cols()[col] if 0 <= col < len(self._cols()) else {}
            key = cd.get('key', '')
            if key in ('seq', 'code', 'unit', 'value') or cd.get('align') == 'center':
                item.setTextAlignment(Qt.AlignCenter | Qt.AlignVCenter)
            self.table.setItem(row, col, item)
        item.setText(str(value))

    def on_cell_changed(self, item):
        if self._loading or self._syncing:
            return
        # 冻结窗格（V3.2）：被编辑格在冻结区时同步镜像内容
        if getattr(self, 'frozen', None) is not None:
            self.frozen.patch_cell(item.row(), item.column())
        row_i, col = item.row(), item.column()
        if row_i >= len(self.current_section.rows):
            # 在空行输入内容 → 自动追加行
            entered = item.text()
            if entered.strip():
                self.push_undo()
                self.current_section.rows.append(Row())
                self.refresh_table()
                # 追加后把已输入的值写回新行（用保存的文本，item 已被重建销毁）
                if row_i < len(self.current_section.rows):
                    self.set_row_value(row_i, col, entered)
            return
        row = self.current_section.rows[row_i]
        key = self.col_key(col)
        text = item.text()
        if key == 'value':
            # V5.1：普通分部的工程量是结果列（不可直接编辑）；
            # 明细子目的工程量格可以直接写公式或数字。
            if not self._is_detail_section():
                return
            self.begin_edit('编辑工程量')
            row.value_text = text
            self.commit_edit()
            self.project.recalc()
            self._update_value_cells()
            self._dirty = True
            return
        if key == 'formula':
            # 公式是边打字边写进模型的：改动前快照在 on_cell_editor_text 里已记下
            self.commit_edit()
        else:
            self.begin_edit('编辑单元格')
        if key == 'no_count':
            row.no_count = (item.checkState() == Qt.Checked)
        elif hasattr(row, key):
            setattr(row, key, text)
        else:
            row.custom[key] = text
        if key != 'formula':
            self.commit_edit()
        # 表格里改公式时，同步辅助框（着色显示）
        if key == 'formula':
            self._formula_row = row_i
            self._formula_col = col
            if self.formula_help.isReadOnly():
                self.formula_help.setReadOnly(False)
                self.formula_help.setStyleSheet('background:#ffffff;')
            self.formula_help.setTextSilent(text)
        # V3.9：备注列 / 自定义列里写公式（以 = 开头或含单元格引用）同样参与重算
        if key in ('formula', 'no_count') or self._col_is_formula_cell(key):
            self.project.recalc()
            # 只刷新工程量列与公式格的计算结果，不整表重建，避免打断正在进行的单元格输入
            self._update_value_cells()
            self._dirty = True
        elif key == 'unit':
            # 单位变了 → 该行工程量的小数位跟着变，只刷显示不重建表格
            self._update_value_cells()
            self._dirty = True
        # V3.7.5：文本里带换行符（Alt+Enter）→ 按行数撑高该行
        if '\n' in text:
            try:
                self._fit_row_height(item.row())
            except Exception:
                pass

    def set_row_value(self, row_i, col, text):
        """把值写入指定行（供空行追加时用）。"""
        if row_i >= len(self.current_section.rows):
            return
        row = self.current_section.rows[row_i]
        key = self.col_key(col)
        if key == 'no_count':
            row.no_count = (text == '是')
        elif key and key != 'value':
            self._set_cell_text(row_i, key, text)
        if key == 'formula':
            self._formula_row = row_i
            self._formula_col = col
            self.formula_help.setTextSilent(text)
        self.project.recalc()
        self.refresh_table()

    # ---------------- 图纸列（V3.7.5） ----------------

    def _img_row(self):
        """当前行对应的模型 Row（越界 / 空行返回 None）。"""
        sec = self.current_section
        r = self.table.currentRow()
        if sec is None or r < 0 or r >= len(sec.rows):
            return None
        return sec.rows[r]

    def img_thumb_for(self, row_i):
        """委托画格用：第 row_i 行的图纸缩略图 QPixmap（无则 None）。"""
        try:
            sec = self.current_section
            if sec is None or row_i < 0 or row_i >= len(sec.rows):
                return None
            return decode_img(getattr(sec.rows[row_i], 'img', None), thumb=True)
        except Exception:
            return None

    def _img_col_index(self):
        for j, cd in enumerate(self._cols()):
            if cd['key'] == 'img':
                return j
        return -1

    def set_row_img_pixmap(self, pix, path=''):
        """把图片设到当前行的图纸列（记撤销、刷新表格与预览）。"""
        row = self._img_row()
        if row is None:
            self.status.showMessage('请先点选一行计算式，再设置图纸', 3000)
            return
        d = encode_img(pix, path)
        if d is None:
            QMessageBox.information(self, APP_NAME, '图片读取失败，请换一张试试。')
            return
        self.push_undo('设置图纸')
        row.img = d
        self._dirty = True
        self.refresh_table()
        self._update_img_preview()
        self.status.showMessage('已设置图纸（%d×%d）' % img_size(d), 3000)

    def capture_row_img(self):
        """区域截图 → 设为当前行图纸。"""
        if self._img_row() is None:
            self.status.showMessage('请先点选一行计算式，再截图', 3000)
            return
        self.showMinimized()
        try:
            QTimer.singleShot(300, self._capture_after_min)
        except Exception:
            self._capture_after_min()

    def _capture_after_min(self):
        try:
            pix = capture_region()
        finally:
            self.showNormal()
            self.activateWindow()
        if pix is not None and not pix.isNull():
            self.set_row_img_pixmap(pix)

    def pick_row_img(self):
        """选择图片文件 → 设为当前行图纸。"""
        path, _ = QFileDialog.getOpenFileName(
            self, '选择图纸', '', '图片文件 (*.png *.jpg *.jpeg *.bmp *.gif);;所有文件 (*.*)')
        if not path:
            return
        pix = QPixmap(path)
        if pix.isNull():
            QMessageBox.information(self, APP_NAME, '无法读取该图片文件。')
            return
        self.set_row_img_pixmap(pix, path)

    def paste_row_img(self):
        """剪贴板里的图片 → 设为当前行图纸。"""
        cb = QApplication.clipboard()
        pix = cb.pixmap()
        if pix is None or pix.isNull():
            self.status.showMessage('剪贴板里没有图片（可先在聊天窗口/看图软件里复制图片）', 4000)
            return
        self.set_row_img_pixmap(pix)

    def clear_row_img(self):
        row = self._img_row()
        if row is None or not getattr(row, 'img', None):
            return
        self.push_undo('清除图纸')
        row.img = None
        self._dirty = True
        self.refresh_table()
        self._update_img_preview()

    def save_row_img(self):
        """当前行图纸另存为图片文件。"""
        row = self._img_row()
        if row is None or not getattr(row, 'img', None):
            return
        pix = decode_img(row.img)
        if pix is None or pix.isNull():
            return
        path, _ = QFileDialog.getSaveFileName(
            self, '另存图纸', os.path.join(os.path.expanduser('~'), 'Desktop', '图纸.png'),
            'PNG (*.png);;JPEG (*.jpg)')
        if not path:
            return
        ok = pix.save(path, 'PNG' if path.lower().endswith('.png') else 'JPG', 92)
        self.status.showMessage('已保存图纸' if ok else '保存失败', 3000)

    def view_row_img(self):
        """放大查看当前行图纸。"""
        row = self._img_row()
        d = getattr(row, 'img', None) if row is not None else None
        if not d:
            # 没图纸时双击 = 直接进入截图
            self.capture_row_img()
            return
        pix = decode_img(d)
        ImageViewerDialog(self, pix,
                          title='图纸 — %s' % ((row.code or row.name or '')[:30] or '当前行'),
                          path=d.get('path', '')).exec_()

    def toggle_img_panel(self, checked=None):
        """显示 / 隐藏右侧图纸预览面板。"""
        p = getattr(self, 'img_panel', None)
        if p is None:
            return
        on = p.isHidden() if checked is None else bool(checked)
        p.setVisible(on)
        self._set_setting('img_panel_visible', on)

    def _update_img_preview(self):
        """选中行变化 / 数据刷新后联动右侧预览。"""
        p = getattr(self, 'img_panel', None)
        if p is None or p.isHidden():
            return
        row = self._img_row()
        d = getattr(row, 'img', None) if row is not None else None
        if not d:
            p.set_image(None)
            return
        pix = decode_img(d)
        cap = ((getattr(row, 'code', '') or '') + ' ' +
               (getattr(row, 'name', '') or '')).strip()[:40]
        p.set_image(pix, cap, d.get('path', ''))

    def _fit_row_height(self, i):
        """单行按内容撑高：带换行符的格按行数、图纸格按缩略图最小高度。"""
        sec = self.current_section
        if sec is None or i < 0 or i >= self.table.rowCount():
            return
        need = 34
        fm = QFontMetrics(self.table.font())
        for j in range(self.table.columnCount()):
            key = self.col_key(j)
            if key == 'img':
                if self.img_thumb_for(i) is not None:
                    need = max(need, 64)
                continue
            it = self.table.item(i, j)
            if it is None:
                continue
            t = it.text()
            if '\n' in t:
                need = max(need, min(300, len(t.split('\n')) * fm.height() + 10))
        self.table.setRowHeight(i, max(self.table.rowHeight(i), need))

    def _apply_special_row_heights(self):
        """整表兜底：图纸格 / 多行格不被默认 34px 行高压住。"""
        try:
            for i in range(self.table.rowCount()):
                self._fit_row_height(i)
        except Exception:
            log_exception('行高兜底')

    def on_img_cell_double_click(self, r, c):
        if self._loading or self.col_key(c) != 'img':
            return
        if r >= len(self.current_section.rows):
            return
        self.view_row_img()

    # ---------------- 选中联动 ----------------

    def on_cell_cursor(self, row, col, prev_row, prev_col):
        """选中单元格：可写公式的列联动辅助框，双向同步；行 / 列高亮随光标重绘。"""
        if self._loading:
            return
        # 行 / 列高亮需要跟着当前单元格重绘（委托在 paint 时读取 currentIndex）
        if getattr(self, '_hilite_row', False) or getattr(self, '_hilite_col', False):
            self.table.viewport().update()
        key = self.col_key(col)
        # V3.9：备注列 / 自定义列也能写公式，辅助框跟着联动
        if self._col_is_formula_cell(key) and 0 <= row < len(self.current_section.rows):
            text = cell_source_text(self.current_section.rows[row], key)
            self._formula_row = row
            self._formula_col = col
            self.formula_help.setReadOnly(False)
            self.formula_help.setStyleSheet('background:#ffffff;')
            self.formula_help.setTextSilent(text)
        else:
            self.formula_help.setReadOnly(True)
            self.formula_help.setStyleSheet('background:#f7f7f7; color:#888;')
            self.formula_help.setPlaceholderText('请选中「计算公式」「备注」或自定义列的单元格，公式将在此同步显示并着色'
                                                 '（明细子目里每一格都能写公式）')
            self.formula_help.setTextSilent('')
            self._formula_row = None
            self._formula_col = None
        # V3.9：状态栏显示当前单元格的地址（列字母 + 行号）
        self._show_cell_address(row, col)
        # V3.7.5：右侧图纸预览跟随选中行
        try:
            self._update_img_preview()
        except Exception:
            pass

    def _show_cell_address(self, row, col):
        """状态栏提示当前单元格的地址（公式里按这个地址引用）。"""
        try:
            addr = self.cell_address(row, col)
            if not addr:
                return
            key = self.col_key(col)
            title = self._col_display_title(
                self._cols()[col]) if 0 <= col < len(self._cols()) else key
            self.lbl_status.setToolTip('当前单元格地址：%s（%s 列，第 %d 行）\n'
                                       '公式里可直接引用，例如 %s*%s'
                                       % (addr, title, row + 1, addr, addr))
        except Exception:
            pass

    def on_note_changed(self):
        """（已取消右侧备注面板，保留空实现兼容旧调用。）"""
        return

    def _on_editor_destroyed(self, *args):
        self._cell_editor = None
        self._ref_anchor = ''
        # 单元格编辑结束：把本次连续输入记成一步可撤销操作
        self.commit_edit()

    def on_cell_editor_text(self, text):
        """表格单元格【正在编辑】→ 逐字实时同步到辅助框、模型与工程量。

        V3.9：计算公式列之外的列（备注 / 自定义列）同样实时同步。
        """
        if self._loading or self._syncing:
            return
        row = self.table.currentRow()
        col = self.table.currentColumn()
        key = self.col_key(col) if col >= 0 else ''
        if col < 0 or not self._col_is_formula_cell(key):
            return
        if row < 0 or row >= len(self.current_section.rows):
            return
        self._syncing = True
        try:
            self.begin_edit('改公式')
            self._formula_row = row
            self._formula_col = col
            # 辅助框保持可编辑，并显示同样的内容（着色）
            if self.formula_help.isReadOnly():
                self.formula_help.setReadOnly(False)
                self.formula_help.setStyleSheet('background:#ffffff;')
            if self.formula_help.toPlainText() != text:
                self.formula_help.setTextSilent(text)
            self._set_cell_text(row, key, text)
            self.project.recalc()
            self._update_value_cells()
            self._dirty = True
        finally:
            self._syncing = False

    def _set_cell_text(self, row_i, key, text):
        """把文本写进指定行的指定列（公式列走 formula 属性，自定义列走 custom）。"""
        row = self.current_section.rows[row_i]
        if key == 'formula':
            row.formula = text
        elif key == 'value':
            # V5.1：明细子目的工程量格自己写公式 / 数字，原文存 value_text
            row.value_text = text
        elif hasattr(row, key):
            setattr(row, key, text)
        else:
            row.custom[key] = text

    def on_formula_help_text(self, text):
        """辅助框内输入 → 实时写回当前绑定的单元格（及正在编辑的编辑器）并着色。"""
        if self._loading or self._syncing or self.formula_help.isReadOnly():
            return
        row = self._formula_row
        col = self._formula_col
        if row is None or col is None or row < 0 or row >= len(self.current_section.rows):
            # 若当前选中的是可写公式的列，用当前行
            cur = self.table.currentRow()
            c = self.table.currentColumn()
            if c >= 0 and self._col_is_formula_cell(self.col_key(c)) \
                    and 0 <= cur < len(self.current_section.rows):
                row, col = cur, c
                self._formula_row, self._formula_col = row, col
            else:
                return
        key = self.col_key(col)
        self._syncing = True
        try:
            self.begin_edit('改公式')
            self._set_cell_text(row, key, text)
            # 同步表格单元格文本（静默，避免触发 itemChanged 递归）
            it = self.table.item(row, col)
            if it is not None and it.text() != text:
                self._loading = True
                it.setText(text)
                self._loading = False
            # 若该单元格正处于编辑状态，编辑器内容也要同步，
            # 否则结束编辑时旧内容会覆盖辅助框，破坏双向同步。
            ed = self._cell_editor
            if ed is not None:
                try:
                    if ed.text() != text:
                        ed.blockSignals(True)
                        ed.setText(text)
                        ed.blockSignals(False)
                except RuntimeError:
                    self._cell_editor = None
            self.project.recalc()
            # 只更新计算结果，避免整表刷新打断输入
            self._update_value_cells()
            self._dirty = True
        finally:
            self._syncing = False

    def _update_value_cells(self):
        """只刷新工程量列与公式格的计算结果，不重建整个表格。"""
        calc = self.calc_keys()
        for r in range(len(self.current_section.rows)):
            row_obj = self.current_section.rows[r]
            prec = self.row_precision(row_obj)
            for c in range(self.table.columnCount()):
                key = self.col_key(c)
                if key == 'value':
                    it = self.table.item(r, c)
                    if it is not None:
                        self._loading = True
                        # V5.1：明细子目的工程量格算不出来时显示原文，
                        # 免得用户以为格子里什么都没写。
                        it.setText(self.cell_text_for(row_obj, 'value'))
                        it.setForeground(QColor('C00000') if row_obj.error else QColor('000000'))
                        self._loading = False
                    continue
                if key not in calc:
                    continue
                # V3.9：备注列 / 自定义列里写了公式 → 刷新成算出来的数值
                cc = (getattr(row_obj, 'cell_calc', None) or {}).get(key)
                if not cc:
                    continue
                it = self.table.item(r, c)
                if it is None:
                    continue
                self._loading = True
                if cc.get('value') is not None:
                    it.setText(fmt_num(cc['value'], prec))
                if cc.get('error'):
                    it.setForeground(QColor('C00000'))
                    it.setToolTip(cc['error'])
                self._loading = False
        sec = self.current_section
        self.lbl_status.setText('%s：%d 行' % (sec.name, len(sec.rows)))
        self.update_selection_stats()
        self.schedule_summary_refresh()

    def apply_formula_help(self):
        """把辅助框内容写入当前绑定的单元格（Ctrl+Enter / 写入按钮）。"""
        if self.formula_help.isReadOnly():
            return
        row = self._formula_row
        col = self._formula_col
        if row is None or col is None or row < 0 or row >= len(self.current_section.rows):
            return
        text = self.formula_help.toPlainText()
        key = self.col_key(col)
        self._set_cell_text(row, key, text)
        it = self.table.item(row, col)
        if it is not None and it.text() != text:
            self._loading = True
            it.setText(text)
            self._loading = False
        self.project.recalc()
        self._update_value_cells()
        self._dirty = True
        self.commit_edit()

    # ---------------- 粘贴（V3.3：WPS / 外部文本 / 本表复制剪切通吃） ----------------
    def paste_from_clipboard(self):
        self.paste_dispatch(QApplication.clipboard().text())

    def paste_dispatch(self, text=''):
        """先认本表结构化数据（内部复制/剪切），否则按普通文本（WPS/外部/本表 TSV）粘贴。"""
        md = QApplication.clipboard().mimeData()
        # V3.7.5：当前列是「图纸」且剪贴板是图片 → 贴成当前行图纸
        try:
            if (self.col_key(self.table.currentColumn()) == 'img'
                    and md is not None and md.hasImage()):
                self.paste_row_img()
                return
        except Exception:
            pass
        if md is not None and md.hasFormat(CB_ROWS_MIME):
            try:
                payload = json.loads(bytes(md.data(CB_ROWS_MIME)).decode('utf-8'))
                if payload.get('kind') == 'calcbook-rows' and payload.get('rows'):
                    if self.paste_internal_rows(payload):
                        return
            except Exception:
                pass                       # 结构化数据坏了就退回文本粘贴
        self.paste_text(text or '')

    def _paste_anchor(self):
        """粘贴锚点：优先选中区域左上角，其次当前格。"""
        sel = self.table.selectionModel()
        sel_indexes = sel.selectedIndexes() if sel is not None else []
        if sel_indexes:
            return min(i.row() for i in sel_indexes), min(i.column() for i in sel_indexes)
        return max(self.table.currentRow(), 0), max(self.table.currentColumn(), 0)

    def paste_internal_rows(self, payload):
        """把本表复制/剪切的整行数据插入到当前位置之前（原有数据顺延，不覆盖）。"""
        if not payload.get('full_row'):
            return False
        src_rows = payload.get('rows') or []
        if not src_rows:
            return False
        sec = self.current_section
        start_row, start_col = self._paste_anchor()
        del start_col
        start_row = min(start_row, len(sec.rows))
        cut = bool(payload.get('cut'))
        self.push_undo('粘贴' + ('（剪切移动）' if cut else '（复制插入）'))
        # 逐行构造新 Row，id 重新生成，避免与源行重复
        inserted = []
        for rd in src_rows:
            nr = Row.from_dict(dict(rd))
            nr.id = uuid.uuid4().hex[:12]
            inserted.append(nr)
        sec.rows[start_row:start_row] = inserted
        self.project.recalc()
        self.refresh_table()
        self._dirty = True
        self.status.showMessage(
            '已%s %d 行到当前位置（原有数据已顺延，未覆盖）：Ctrl+Z 可撤销'
            % ('移动' if cut else '复制', len(inserted)), 5000)
        return True

    def paste_text(self, text):
        if not text:
            return
        lines = text.replace('\r\n', '\n').replace('\r', '\n').rstrip('\n').split('\n')
        if not lines:
            return
        rows = [ln.split('\t') for ln in lines]
        start_row, start_col = self._paste_anchor()
        sec = self.current_section
        need = start_row + len(rows)
        before_n = len(sec.rows)
        self.push_undo('粘贴')
        # 粘贴行数超过现有行数时，自动在末尾补足空行，数据才能完整落位
        while len(sec.rows) < need:
            sec.rows.append(Row())
        added = len(sec.rows) - before_n
        cols = self._cols()
        # V3.4：从锚点开始按“表头视觉顺序”落列，移动列后仍贴到用户看到的位置
        vis_order = self.visual_col_order()
        try:
            v_start = vis_order.index(start_col)
        except ValueError:
            v_start = 0 if vis_order else start_col
        self._loading = True
        for i, cells in enumerate(rows):
            r = start_row + i
            for j, val in enumerate(cells):
                v = v_start + j
                if v >= len(vis_order):
                    break
                c = vis_order[v]
                key = cols[c]['key']
                if key == 'value':
                    continue
                val = val.rstrip()
                # V3.7.0：粘贴时自动识别 ◇注释(GCL) —— ◇ 之后的内容转到“备注”列
                if '◇' in val and key != 'remark' and self.opt('paste_gcl', True):
                    head, _, tail = val.partition('◇')
                    val = head.rstrip()
                    tail = tail.strip()
                    if tail and any(cc['key'] == 'remark' for cc in cols):
                        row = sec.rows[r]
                        old = (getattr(row, 'remark', '') or '')
                        row.remark = (old + ' ' if old else '') + tail
                if key == 'no_count':
                    row = sec.rows[r]
                    row.no_count = val.strip() == '是'
                elif hasattr(sec.rows[r], key):
                    setattr(sec.rows[r], key, val)
                else:
                    sec.rows[r].custom[key] = val
        self._loading = False
        self.project.recalc()
        self.refresh_table()
        msg = f'已粘贴 {len(rows)} 行 × {max(len(x) for x in rows)} 列'
        if added:
            msg += f'，已自动新增 {added} 行'
        self._dirty = True
        self.status.showMessage(msg, 4000)

    # ---------------- 导入表格文件（xlsx / csv / txt） ----------------
    def import_table(self):
        from ui_import import ImportTableDialog, read_table_file, trim_data
        path, _ = QFileDialog.getOpenFileName(
            self, '导入表格文件', '',
            '表格文件 (*.xlsx *.csv *.txt);;Excel 工作簿 (*.xlsx);;'
            'CSV 文件 (*.csv);;文本文件 (*.txt);;所有文件 (*)')
        if not path:
            return
        sec = self.current_section
        dlg = ImportTableDialog(self, self._cols(),
                                default_row=len(sec.rows) + 1, path=path)
        if dlg.exec_() != QDialog.Accepted:
            return
        pairs = dlg.map_pairs()
        src_rows = dlg.data_from()
        tgt0 = dlg.target_row0()          # None=追加到末尾
        if tgt0 is None:
            tgt0 = len(sec.rows)
        need = tgt0 + len(src_rows)
        before_n = len(sec.rows)
        self.push_undo('导入表格')
        # 行数不够时自动在末尾补足空行
        while len(sec.rows) < need:
            sec.rows.append(Row())
        added = len(sec.rows) - before_n
        cols = self._cols()
        self._loading = True
        n_cells = 0
        for i, srow in enumerate(src_rows):
            row = sec.rows[tgt0 + i]
            for si, key in pairs:
                val = srow[si].strip() if si < len(srow) else ''
                if key == 'no_count':
                    row.no_count = val in ('是', '√', 'Y', 'y', '1', 'true', 'True')
                    n_cells += 1
                    continue
                if not any(c['key'] == key for c in cols):
                    continue
                if hasattr(row, key) and key != 'value':
                    setattr(row, key, val)
                else:
                    row.custom[key] = val
                n_cells += 1
        self._loading = False
        self.project.recalc()
        self.refresh_table()
        self._dirty = True
        msg = f'已导入 {len(src_rows)} 行 × {len(pairs)} 列（共 {n_cells} 个单元格）'
        if added:
            msg += f'，已自动新增 {added} 行'
        if tgt0:
            msg += f'，写入位置：第 {tgt0 + 1} 行起'
        self.status.showMessage(msg, 6000)

    # ---------------- 树节点操作（单项工程 / 单位工程 / 分部 / 分项 …） ----------------
    def _tree_section(self):
        """当前操作对象：优先取导航树里选中的节点，避免界面选中与内部状态不一致。"""
        it = self.tree.currentItem()
        if it is not None:
            sec = self.find_section(it.data(0, Qt.UserRole))
            if sec is not None:
                self.current_section = sec
                return sec
        return self.current_section

    def add_section(self):
        """新建同级节点（与当前节点同一层级）。"""
        sec = self._tree_section()
        if sec is None:
            return
        if self.project.is_book(sec):
            return self.add_book()
        parent = sec.parent
        if parent is None:
            return
        name = self.project.new_child_name(parent)
        self.push_undo('新建' + self.project.next_level_of(parent))
        new = Section(name, parent)
        self._apply_default_rows(new)
        try:
            idx = parent.children.index(sec) + 1
        except ValueError:
            idx = len(parent.children)
        parent.children.insert(idx, new)
        self.refresh_tree()
        self.select_section(new)
        self._dirty = True
        self.status.showMessage('已新建%s「%s」' % (self.project.level_of(new), new.name), 3000)

    def add_child_section(self):
        """新建下一级节点（当前节点的子节点）。"""
        sec = self._tree_section()
        if sec is None:
            return
        name = self.project.new_child_name(sec)
        label = self.project.next_level_of(sec)
        self.push_undo('新建' + label)
        new = sec.add_child(name)
        self._apply_default_rows(new)
        # V3.9.1：新建的下一级就是一张新计算表，同样自动带「构件数量」列
        added_qty = self.project.ensure_detail_qty(new)
        sec.expanded = True
        self.refresh_tree()
        self.select_section(new)
        self._dirty = True
        self.status.showMessage('已新建%s「%s」%s' % (
            label, new.name, '（已自动加「构件数量」列）' if added_qty else ''), 3000)

    def select_section(self, sec):
        if sec is None:
            return
        it = self._find_tree_item(sec.id)
        if it is not None:
            p = it.parent()
            while p is not None:
                p.setExpanded(True)
                p = p.parent()
            self.tree.setCurrentItem(it)
            self.tree.scrollToItem(it)
        self.current_section = sec
        self.refresh_table()

    def _on_tree_double(self):
        self.rename_section()

    def rename_section(self):
        sec = self._tree_section()
        if sec is None:
            return
        if self.project.is_book(sec):
            return self.rename_book()
        label = self.project.level_of(sec)
        name, ok = QInputDialog.getText(self, '重命名' + label, label + '名称：',
                                        QLineEdit.Normal, sec.name)
        if ok and name.strip():
            self.push_undo('重命名')
            sec.name = name.strip()
            self.refresh_tree()
            self.select_section(sec)
            self._dirty = True

    def delete_section(self):
        sec = self._tree_section()
        if sec is None:
            return
        if self.project.is_book(sec):
            return self.delete_book()
        label = self.project.level_of(sec)
        cnt_sec = len(list(sec.iter_self_and_desc())) - 1
        cnt_row = sum(len(s.rows) for s in sec.iter_self_and_desc())
        msg = '确定删除%s「%s」？' % (label, sec.name)
        if cnt_sec or cnt_row:
            msg += '\n（包含 %d 个下级节点、%d 行数据）' % (cnt_sec, cnt_row)
        msg += '\n\n只删除该节点及其下级，不影响同级或上级。'
        if QMessageBox.question(self, '确认删除', msg,
                                QMessageBox.Yes | QMessageBox.No) == QMessageBox.Yes:
            self.push_undo('删除' + label)
            parent = sec.parent
            if parent:
                parent.children.remove(sec)
            self.current_section = parent if parent else self.project.root
            self.refresh_tree()
            self.select_section(self.current_section)
            self._dirty = True

    def move_section_up(self):
        self._move_section(-1)

    def move_section_down(self):
        self._move_section(1)

    def _move_section(self, delta):
        """上移 / 下移：同一层内换位置（单项工程也支持调整顺序）。"""
        sec = self._tree_section()
        if sec is None:
            return
        if self.project.is_book(sec):
            lst = self.project.books
        elif sec.parent is not None:
            lst = sec.parent.children
        else:
            lst = None
        if not lst or sec not in lst:
            self.status.showMessage('当前节点无法移动', 2500)
            return
        i = lst.index(sec)
        j = i + delta
        if not (0 <= j < len(lst)):
            self.status.showMessage('已到%s，不能再%s'
                                    % ('最前' if delta < 0 else '最后',
                                       '上移' if delta < 0 else '下移'), 3000)
            return
        self.push_undo('上移' if delta < 0 else '下移')
        lst[i], lst[j] = lst[j], lst[i]
        self.refresh_tree()
        self.select_section(sec)
        self._dirty = True
        self.status.showMessage('已%s「%s」' % ('上移' if delta < 0 else '下移', sec.name), 2500)

    def promote_section(self):
        """升级：往上提一层，成为原父节点的兄弟。"""
        sec = self._tree_section()
        if sec is None:
            return
        if self.project.is_book(sec):
            self.status.showMessage('「%s」已是最顶层（%s），不能再升级'
                                    % (sec.name, self.project.level_of(sec)), 3000)
            return
        old_parent = sec.parent
        if old_parent is None or self.project.is_book(old_parent):
            self.status.showMessage('「%s」已是一级%s，不能再升级'
                                    % (sec.name, self.project.level_of(sec)), 3000)
            return
        grand = old_parent.parent
        if grand is None:
            return
        self.push_undo('升级')
        old_parent.children.remove(sec)
        sec.parent = grand
        idx = grand.children.index(old_parent) + 1
        grand.children.insert(idx, sec)
        self.refresh_tree()
        self.select_section(sec)
        self._dirty = True
        self.status.showMessage('已升级：现在是%s「%s」'
                                % (self.project.level_of(sec), sec.name), 3000)

    def demote_section(self):
        """降级：挂到同级前一个节点下面（下移一层）。"""
        sec = self._tree_section()
        if sec is None:
            return
        if self.project.is_book(sec):
            self.status.showMessage('「%s」是最顶层（%s），不能降级'
                                    % (sec.name, self.project.level_of(sec)), 3000)
            return
        siblings = sec.parent.children if sec.parent else []
        if sec not in siblings:
            return
        i = siblings.index(sec)
        if i == 0:
            self.status.showMessage('前面没有同级节点可以挂靠，无法降级', 3000)
            return
        prev = siblings[i - 1]
        self.push_undo('降级')
        siblings.remove(sec)
        sec.parent = prev
        prev.children.append(sec)
        prev.expanded = True
        self.refresh_tree()
        self.select_section(sec)
        self._dirty = True
        self.status.showMessage('已降级：现在是%s「%s」的下级'
                                % (self.project.level_of(prev), sec.name), 3000)

    def level_setup(self):
        """层级设置：自定义 单项工程 / 单位工程 / 分部工程 / 分项工程 的名字与层数。"""
        dlg = QDialog(self)
        dlg.setWindowTitle('层级设置')
        dlg.resize(420, 360)
        v = QVBoxLayout(dlg)
        tip = QLabel('按从上到下的顺序填写每一级的名称（第一级就是导航栏最顶层）。\n'
                     '可以增删层级、改名，例如改成 标段 / 单位工程 / 分部 / 分项。\n'
                     '新建节点会自动使用下一级的名称。')
        tip.setWordWrap(True)
        tip.setStyleSheet('color:#555;')
        v.addWidget(tip)
        lst = QListWidget()
        lst.setDragDropMode(QAbstractItemView.InternalMove)
        for name in (self.project.levels or DEFAULT_LEVELS):
            it = QListWidgetItem(name)
            it.setFlags(it.flags() | Qt.ItemIsEditable)
            lst.addItem(it)
        v.addWidget(lst, 1)
        bar = QHBoxLayout()
        b_add = QPushButton('添加一级')
        b_del = QPushButton('删除选中')
        b_up = QPushButton('上移')
        b_down = QPushButton('下移')
        b_def = QPushButton('恢复默认')
        for b in (b_add, b_del, b_up, b_down, b_def):
            bar.addWidget(b)
        bar.addStretch(1)
        v.addLayout(bar)

        def add_level():
            it = QListWidgetItem('新层级%d' % (lst.count() + 1))
            it.setFlags(it.flags() | Qt.ItemIsEditable)
            lst.addItem(it)
            lst.setCurrentItem(it)
            lst.editItem(it)
        def del_level():
            r = lst.currentRow()
            if r >= 0 and lst.count() > 1:
                lst.takeItem(r)
        def move(delta):
            r = lst.currentRow()
            j = r + delta
            if r >= 0 and 0 <= j < lst.count():
                it = lst.takeItem(r)
                lst.insertItem(j, it)
                lst.setCurrentRow(j)
        b_add.clicked.connect(add_level)
        b_del.clicked.connect(del_level)
        b_up.clicked.connect(lambda: move(-1))
        b_down.clicked.connect(lambda: move(1))
        b_def.clicked.connect(lambda: (lst.clear(), [lst.addItem(QListWidgetItem(x))
                                                     for x in DEFAULT_LEVELS]))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText('确定')
        bb.button(QDialogButtonBox.Cancel).setText('取消')
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        v.addWidget(bb)
        if dlg.exec_() != QDialog.Accepted:
            return
        names = [(lst.item(i).text() or '').strip() for i in range(lst.count())]
        names = [n for n in names if n]
        if not names:
            QMessageBox.information(self, APP_NAME, '至少要保留一级名称。')
            return
        self.push_undo('层级设置')
        self.project.levels = names
        self.refresh_tree()
        self._dirty = True
        self.status.showMessage('层级已更新：' + ' > '.join(names), 4000)

    # ---------------- 单项工程（多文档）操作 ----------------
    def add_book(self):
        top = self.project.level_name(0)
        name, ok = QInputDialog.getText(self, '新建' + top, top + '名称：',
                                        QLineEdit.Normal, self.project.new_book_name())
        if not ok or not name.strip():
            return
        self.push_undo('新建' + top)
        book = self.project.add_book(name.strip())
        self.project.recalc()
        self.refresh_tree()
        self.select_section(book)
        self._dirty = True
        self.status.showMessage('已新建%s「%s」' % (top, book.name), 3000)

    def rename_book(self):
        book = self._tree_section()
        if not self.project.is_book(book):
            return
        top = self.project.level_name(0)
        name, ok = QInputDialog.getText(self, '重命名' + top, top + '名称：',
                                        QLineEdit.Normal, book.name)
        if ok and name.strip():
            self.push_undo('重命名')
            book.name = name.strip()
            self.refresh_tree()
            self.select_section(book)
            self._dirty = True

    def delete_book(self):
        book = self._tree_section()
        if not self.project.is_book(book):
            return
        top = self.project.level_name(0)
        if self.project.is_first_book(book):
            QMessageBox.information(self, APP_NAME,
                                    '「%s」是工程的主%s，不可删除。\n'
                                    '如需清空内容，可右键工作区左上角“删除全部数据”，'
                                    '或在上面新建别的%s。' % (book.name, top, top))
            return
        cnt_sec = len(list(book.iter_self_and_desc())) - 1
        cnt_row = sum(len(s.rows) for s in book.iter_self_and_desc())
        msg = '确定删除%s「%s」？' % (top, book.name)
        if cnt_sec or cnt_row:
            msg += '\n（包含 %d 个下级节点、%d 行数据）' % (cnt_sec, cnt_row)
        if QMessageBox.question(self, '确认删除', msg,
                                QMessageBox.Yes | QMessageBox.No) == QMessageBox.Yes:
            self.push_undo('删除' + top)
            self.project.remove_book(book)
            self.current_section = self.project.books[0]
            self.project.recalc()
            self.refresh_tree()
            self.refresh_table()
            self._dirty = True

    # ---------------- 项目结构：节点复制 / 粘贴 ----------------
    def _clone_section(self, sec, parent=None):
        """深拷贝一个树节点（含下级节点与全部数据行），并重新生成 id。"""
        new = Section(sec.name, parent)
        new.expanded = getattr(sec, 'expanded', True)
        new.link = getattr(sec, 'link', '')          # V3.7.6 链接一起复制
        new.col_titles = dict(getattr(sec, 'col_titles', {}) or {})  # V3.7.9 列名覆盖
        # V3.9.1：分部自己的附加列（构件数量）跟着节点一起复制
        new.extra_columns = [dict(c) for c in (getattr(sec, 'extra_columns', None) or [])]
        # V5.1：明细子目标记跟着复制（明细表每格都能写公式）
        new.is_detail = bool(getattr(sec, 'is_detail', False))
        new.rows = []
        for r in getattr(sec, 'rows', []) or []:
            nr = Row.from_dict(r.to_dict())
            nr.id = new_id()
            new.rows.append(nr)
        new.children = [self._clone_section(c, new) for c in getattr(sec, 'children', []) or []]
        return new

    def _section_to_text(self, sec, level=0):
        """节点转成带缩进的纯文本，方便贴到别处看。"""
        lines = ['%s%s' % ('　' * level, sec.name)]
        for c in getattr(sec, 'children', []) or []:
            lines.extend(self._section_to_text(c, level + 1))
        for r in getattr(sec, 'rows', []) or []:
            lines.append('%s- %s %s %s' % ('　' * (level + 1), r.code or '',
                                           r.name or '', r.formula or ''))
        return lines

    def copy_tree_section(self, *args):
        """复制当前节点（计算书 / 单项 / 单位 / 分部 / 分项 都可以）。"""
        sec = self._tree_section()
        if sec is None:
            self.status.showMessage('请先在项目结构里选中要复制的节点', 3000)
            return
        self._clip_section = self._clone_section(sec)
        try:
            QApplication.clipboard().setText('\n'.join(self._section_to_text(sec)))
        except Exception:
            pass
        self.status.showMessage('已复制%s「%s」（含下级与数据行），'
                                '可在任意节点上右键“粘贴”'
                                % (self.project.level_of(sec), sec.name), 6000)

    def paste_tree_section(self, mode='child'):
        """把复制的节点粘贴为下级（child）或同级（sibling）。"""
        clip = getattr(self, '_clip_section', None)
        if clip is None:
            self.status.showMessage('剪贴板里没有可粘贴的节点（请先“复制”）', 3000)
            return
        sec = self._tree_section()
        if sec is None:
            sec = self.project.root
        new = self._clone_section(clip)
        self.push_undo('粘贴节点')
        if mode == 'sibling':
            if self.project.is_book(sec):
                # 计算书同级 → 追加到计算书列表末尾
                new.parent = None
                new.name = self._unique_book_name(new.name)
                self.project.books.append(new)
            else:
                parent = sec.parent
                if parent is None:
                    self.status.showMessage('该节点没有上级，无法按同级粘贴', 3000)
                    return
                new.parent = parent
                new.name = self._unique_child_name(parent, new.name)
                try:
                    idx = parent.children.index(sec) + 1
                except ValueError:
                    idx = len(parent.children)
                parent.children.insert(idx, new)
        else:
            parent = sec
            new.parent = parent
            new.name = self._unique_child_name(parent, new.name)
            parent.children.append(new)
            parent.expanded = True
        self.project.recalc()
        self.refresh_tree()
        self.select_section(new)
        self._dirty = True
        self.status.showMessage('已粘贴%s「%s」' % (self.project.level_of(new), new.name), 4000)

    def _unique_book_name(self, name):
        used = [b.name for b in self.project.books]
        return self._pick_free_name(name, used)

    def _unique_child_name(self, parent, name):
        used = [c.name for c in parent.children]
        return self._pick_free_name(name, used)

    @staticmethod
    def _pick_free_name(name, used):
        if name not in used:
            return name
        i = 2
        while ('%s(%d)' % (name, i)) in used:
            i += 1
        return '%s(%d)' % (name, i)

    def tree_menu(self, pos):
        # 右键时先选中鼠标指向的项，确保操作针对该项本身
        item = self.tree.itemAt(pos)
        sec = None
        if item:
            self.tree.setCurrentItem(item)
            sid = item.data(0, Qt.UserRole)
            sec = self.find_section(sid)
            if sec:
                self.current_section = sec
        if sec is None:
            sec = self._tree_section()
        proj = self.project
        top = proj.level_name(0)
        is_book_target = proj.is_book(sec)
        level = proj.level_of(sec)
        next_level = proj.next_level_of(sec)
        menu = QMenu(self)
        menu.addAction('新建%s' % top, self.add_book)
        menu.addSeparator()
        if is_book_target:
            menu.addAction('重命名 F2', self.rename_section)
            act = menu.addAction('删除%s' % top, self.delete_book)
            act.setEnabled(not proj.is_first_book(sec))
            if proj.is_first_book(sec):
                act.setToolTip('第一个%s不可删除' % top)
            menu.addSeparator()
            bi = proj.books.index(sec) if sec in proj.books else -1
            a_up = menu.addAction('上移（调整%s顺序）' % top, self.move_section_up)
            a_up.setEnabled(bi > 0)
            a_dn = menu.addAction('下移（调整%s顺序）' % top, self.move_section_down)
            a_dn.setEnabled(0 <= bi < len(proj.books) - 1)
            menu.addSeparator()
            menu.addAction('新建下一级（%s）' % next_level, self.add_child_section)
        else:
            siblings = sec.parent.children if sec.parent is not None else []
            i = siblings.index(sec) if sec in siblings else -1
            menu.addAction('新建下一级（%s）' % next_level, self.add_child_section)
            menu.addAction('新建同级（%s）' % level, self.add_section)
            menu.addAction('重命名 F2', self.rename_section)
            menu.addSeparator()
            a_up = menu.addAction('上移', self.move_section_up)
            a_up.setEnabled(i > 0)
            a_dn = menu.addAction('下移', self.move_section_down)
            a_dn.setEnabled(0 <= i < len(siblings) - 1)
            a_pro = menu.addAction('升级（提上一层）', self.promote_section)
            a_pro.setEnabled(sec.parent is not None and not proj.is_book(sec.parent))
            a_dem = menu.addAction('降级（挂到上一个下面）', self.demote_section)
            a_dem.setEnabled(i > 0)
            menu.addSeparator()
            menu.addAction('删除%s' % level, self.delete_section)
        # 工具栏不再放“工程信息”按钮，改到树右键里，需要改时随时能改
        menu.addSeparator()
        # V3.7.6：明细子目 + 节点链接（工具栏「插入明细」取消后挪到这里）
        menu.addAction('插入明细子目', self.insert_detail_node)
        if not proj.is_book(sec):
            menu.addAction('设置链接…', self.set_section_link)
            if getattr(sec, 'link', ''):
                menu.addAction('打开链接', self.open_section_link)
                menu.addAction('清除链接', self.clear_section_link)
        menu.addAction('复制本节点（含下级与数据）', self.copy_tree_section)
        act_paste_child = menu.addAction('粘贴为下级节点', lambda: self.paste_tree_section('child'))
        act_paste_sib = menu.addAction('粘贴为同级节点', lambda: self.paste_tree_section('sibling'))
        has_clip = getattr(self, '_clip_section', None) is not None
        act_paste_child.setEnabled(has_clip)
        act_paste_sib.setEnabled(has_clip)
        act_paste_child.setToolTip('复制后可用' if has_clip else '请先复制一个节点')
        act_paste_sib.setToolTip('复制后可用' if has_clip else '请先复制一个节点')
        menu.addSeparator()
        menu.addAction('层级设置（自定义各层名称）…', self.level_setup)
        menu.addAction('工程信息设置…', self.edit_info)
        menu.exec_(self.tree.mapToGlobal(pos))

    # ---------------- 行操作 ----------------
    def _ask_insert_count(self, title, settings_key, max_n):
        """V3.7.3：插入行/列前问一次数量，记住上次值（存 QSettings）。"""
        try:
            last = int(self.settings.value(settings_key, 1) or 1)
        except Exception:
            last = 1
        last = max(1, min(last, max_n))
        n, ok = QInputDialog.getInt(self, title, '数量：', last, 1, max_n)
        if not ok:
            return 0
        self.settings.setValue(settings_key, n)
        return n

    def insert_rows(self, row, count=1):
        """在 row 位置插入 count 个空行（V3.7.3 支持批量）。"""
        sec = self.current_section
        row = max(0, min(int(row), len(sec.rows)))
        cap = MAX_ROWS - len(sec.rows)
        if cap <= 0:
            QMessageBox.information(self, APP_NAME,
                                    '已达到最大行数（%d 行），无法继续插入。' % MAX_ROWS)
            return
        count = max(1, min(int(count), cap))
        self.push_undo('插入行')
        unit = self._auto_unit_for(sec)
        news = []
        for _ in range(count):
            r = Row()
            if unit:
                r.unit = unit
            news.append(r)
        sec.rows[row:row] = news
        self.project.recalc()
        self.refresh_table()
        self._dirty = True
        self.table.setCurrentCell(min(row, self.table.rowCount() - 1), 0)
        if count > 1:
            self.status.showMessage('已插入 %d 行（Ctrl+Z 可撤销）' % count, 3000)

    def insert_row(self, *args):
        """插入空行。工具栏/菜单传入的 bool 信号参数会被忽略；
        若显式传入整数行号，则在该行位置插入。"""
        row = None
        for a in args:
            if isinstance(a, int) and not isinstance(a, bool):
                row = a
                break
        if row is None:
            row = self.table.currentRow()
        if row < 0 or row > len(self.current_section.rows):
            row = len(self.current_section.rows)
        self.insert_rows(row, 1)

    def _ask_row_count(self):
        """询问插入行数（不超过剩余上限）。"""
        cap = MAX_ROWS - len(self.current_section.rows)
        if cap <= 0:
            QMessageBox.information(self, APP_NAME,
                                    '已达到最大行数（%d 行），无法继续插入。' % MAX_ROWS)
            return 0
        return self._ask_insert_count('插入行', 'insert_rows_count', cap)

    def append_rows_at_end(self):
        """行号右键「在末尾追加行」：可自定义数量（V3.7.3）。"""
        n = self._ask_row_count()
        if n > 0:
            self.insert_rows(len(self.current_section.rows), n)

    def insert_row_above(self, *args):
        n = self._ask_row_count()
        if n > 0:
            self.insert_rows(max(self.table.currentRow(), 0), n)

    def insert_row_below(self, *args):
        r = self.table.currentRow()
        n = self._ask_row_count()
        if n > 0:
            self.insert_rows(r + 1 if r >= 0 else len(self.current_section.rows), n)

    def enter_on_last_row(self):
        """在最后一行敲回车：自动追加新行并把光标移过去（WPS 同款，V3.3）。"""
        sec = self.current_section
        r = self.table.currentRow()
        c = max(self.table.currentColumn(), 0)
        self.insert_row(len(sec.rows))
        nr = len(self.current_section.rows) - 1
        if nr >= 0:
            self.table.setCurrentCell(nr, min(c, max(0, self.table.columnCount() - 1)))
        self.status.showMessage('已在末尾追加新行', 2000)

    def delete_rows(self, *args):
        rows = sorted({idx.row() for idx in self.table.selectedIndexes()}, reverse=True)
        if not rows and self.table.currentRow() >= 0:
            rows = [self.table.currentRow()]
        if not rows:
            return
        if QMessageBox.question(self, '确认', f'删除选中的 {len(rows)} 行？',
                                QMessageBox.Yes | QMessageBox.No) == QMessageBox.Yes:
            self.push_undo('删除行')
            for i in rows:
                if i < len(self.current_section.rows):
                    del self.current_section.rows[i]
            self.project.recalc()
            self.refresh_table()
            self._dirty = True

    def delete_cells_data(self, *args, record_undo=True):
        """清除选中单元格的数据（保留行列结构），支持单选 / 框选多个单元格。

        这里只清内容，不因为整行 / 整列选中而删除行列；结构删除请用专门的“删除行”菜单。
        record_undo=False 供“剪切单元格”复用（由调用方统一记撤销）。
        """
        sel = self.table.selectionModel()
        indexes = sel.selectedIndexes() if sel is not None else []
        if not indexes:
            r, c = self.table.currentRow(), self.table.currentColumn()
            if r < 0 or c < 0:
                return
            indexes = [self.table.model().index(r, c)]
        cols = self._cols()
        sec = self.current_section
        touched = 0
        if record_undo:
            self.push_undo('删除单元格数据')
        self._loading = True
        try:
            for idx in indexes:
                r, c = idx.row(), idx.column()
                if r < 0 or r >= len(sec.rows) or c < 0 or c >= len(cols):
                    continue
                row = sec.rows[r]
                key = cols[c]['key']
                if key == 'value':      # 工程量是计算值，随公式重算，不单独清空
                    continue
                if key == 'no_count':
                    row.no_count = False
                elif hasattr(row, key):
                    setattr(row, key, '')
                else:
                    row.custom.pop(key, None)
                it = self.table.item(r, c)
                if it is not None:
                    if key == 'no_count':
                        it.setCheckState(Qt.Unchecked)
                    else:
                        it.setText('')
                touched += 1
        finally:
            self._loading = False
        if touched:
            self.project.recalc()
            self._update_value_cells()
            self._dirty = True

    def delete_selection(self, *args):
        """Delete 快捷键 / 右键菜单：只清除选中单元格内容，不删除行列。"""
        self.delete_cells_data()

    def table_menu(self, pos):
        row = self.table.rowAt(pos.y())
        col = self.table.columnAt(pos.x())
        # 若右键落在已选中的区域内，保留用户框选（便于批量删除单元格数据）；
        # 否则把当前单元格定位到鼠标位置，保证插入/删除针对鼠标所指。
        hit = self.table.indexAt(pos)
        in_selection = hit.isValid() and hit in self.table.selectionModel().selectedIndexes()
        if not in_selection:
            if row >= 0 and col >= 0:
                hit_idx = self.table.model().index(row, col)
                self.table.selectionModel().select(hit_idx, QItemSelectionModel.ClearAndSelect)
                self.table.setCurrentIndex(hit_idx)
        menu = QMenu(self)
        menu.addAction('复制选中单元格  (Ctrl+C)', self.copy_cells)
        menu.addAction('全选表格', self.table.selectAll)
        menu.addSeparator()
        menu.addAction('分类汇总…（按编号/名称/部位/分部/单位合计）', self.data_summary)
        menu.addSeparator()
        menu.addAction('在上方插入行', self.insert_row_above)
        menu.addAction('在下方插入行', self.insert_row_below)
        menu.addSeparator()
        menu.addAction('在此行打断分部（本行起归新分部）', self.split_section_at_row)
        menu.addSeparator()
        # V3.7.5：图纸列右键专属操作（任意行也可用，作用于当前行）
        im = menu.addMenu('图纸（当前行）')
        im.addAction('截图选图纸…', self.capture_row_img)
        im.addAction('选择图片文件…', self.pick_row_img)
        im.addAction('粘贴剪贴板图片', self.paste_row_img)
        row_img = None
        if 0 <= self.table.currentRow() < len(self.current_section.rows):
            row_img = getattr(self.current_section.rows[self.table.currentRow()], 'img', None)
        im.addAction('放大查看', self.view_row_img)
        act = im.addAction('另存为图片…', self.save_row_img)
        act.setEnabled(bool(row_img))
        act = im.addAction('清除图纸', self.clear_row_img)
        act.setEnabled(bool(row_img))
        im.addSeparator()
        im.addAction('显示/隐藏右侧预览', self.toggle_img_panel)
        menu.addSeparator()
        menu.addAction('清除单元格内容  (Delete)', self.delete_cells_data)
        menu.addAction('删除选中行', self.delete_rows)
        menu.addAction('粘贴（WPS / 外部数据 / 本表复制剪切）  (Ctrl+V)',
                       self.paste_from_clipboard)
        menu.addSeparator()
        menu.addAction('格式刷（复制当前单元格格式，再点目标）', self.start_format_painter)
        menu.addAction('排序…', self.sort_dialog)
        menu.addAction('筛选…', self.filter_dialog)
        act_cf = menu.addAction('清除筛选', self.clear_filter)
        act_cf.setEnabled(self._filter is not None)
        menu.addSeparator()
        menu.addAction('设置选中行行高…', self.set_row_height_dialog)
        menu.addAction('设置选中列列宽…', self.set_column_width_dialog)
        menu.addAction('列宽自适应（按内容）', lambda: self.fit_column_widths())
        menu.addAction('行高自适应（按内容）', lambda: self.fit_row_heights())
        menu.addAction('恢复默认行高', self.reset_row_heights)
        menu.addSeparator()
        menu.addAction('填充颜色…', self.fill_color_dialog)
        menu.addAction('清除填充', self.clear_fill)
        menu.addSeparator()
        menu.addAction('单元格字体…', self.cell_font_setup)
        menu.addAction('单元格字体颜色…', self.cell_font_color)
        menu.addAction('清除单元格字体', self.cell_font_clear)
        align_menu = menu.addMenu('单元格对齐')
        align_menu.addAction('靠左对齐', lambda: self.cell_align_set('left'))
        align_menu.addAction('居中对齐', lambda: self.cell_align_set('center'))
        align_menu.addAction('靠右对齐', lambda: self.cell_align_set('right'))
        align_menu.addSeparator()
        align_menu.addAction('恢复默认对齐', lambda: self.cell_align_set('default'))
        menu.addAction('选中单元格转半角（全角→半角）', self.narrow_cells)
        menu.addSeparator()
        # V3.7.6：注释标签入口移到单元格右键（原工具栏按钮取消）
        menu.addAction('注释标签（插入备注标记）', self.insert_annotation_label)
        menu.addAction('标记为不计', self.toggle_no_count)
        menu.addAction('插入合计行（汇总到当前行）', self.insert_total_row)
        menu.addSeparator()
        menu.addAction('设置打印区域（仅打印选中部分）', self.set_print_area)
        menu.addAction('清除打印区域（恢复打印全部）', self.clear_print_area)
        menu.exec_(self.table.mapToGlobal(pos))

    def row_menu(self, pos):
        """行号（表格最左侧）右键：插入/删除行、整行底色、行高自适应。"""
        vh = self.table.verticalHeader()
        row = vh.logicalIndexAt(pos)
        if row < 0:
            return
        self.table.setCurrentCell(row, 0)
        self.table.selectRow(row)
        menu = QMenu(self)
        menu.addAction('在上方插入行', self.insert_row_above)
        menu.addAction('在下方插入行', self.insert_row_below)
        menu.addAction('在末尾追加行', self.append_rows_at_end)
        menu.addAction('插入合计行（汇总到当前行）', self.insert_total_row)
        menu.addAction('在此行打断分部（本行起归新分部）', self.split_section_at_row)
        menu.addSeparator()
        menu.addAction('删除本行', self.delete_rows)
        color_menu = menu.addMenu('本行底色')
        for name, color in ROW_FILL_PRESETS:
            act = color_menu.addAction(name)
            act.setData(color)
            act.triggered.connect(lambda checked=False, c=color: self.apply_fill(c, 'row'))
        color_menu.addSeparator()
        color_menu.addAction('其他颜色…', lambda: self.fill_color_dialog('row'))
        color_menu.addAction('清除本行底色', lambda: self.apply_fill('', 'row'))
        menu.addSeparator()
        menu.addAction('设置本行行高…', lambda r=row: self.set_row_height_dialog([r]))
        menu.addAction('本行行高自适应', lambda: self.fit_row_heights([row]))
        menu.addAction('全部行高自适应', lambda: self.fit_row_heights())
        menu.addAction('全部列宽自适应', lambda: self.fit_column_widths())
        menu.addSeparator()
        # 本行对齐（V3.2）：selectRow 已选中整行，直接按选中格设置
        am = menu.addMenu('本行对齐')
        am.addAction('靠左对齐', lambda: self.cell_align_set('left'))
        am.addAction('居中对齐', lambda: self.cell_align_set('center'))
        am.addAction('靠右对齐', lambda: self.cell_align_set('right'))
        am.addSeparator()
        am.addAction('恢复默认对齐', lambda: self.cell_align_set('default'))
        menu.addSeparator()
        # 冻结窗格（V3.2）：WPS 同款，滚动时冻结行保持可见
        if self.project.freeze_rows > 0:
            menu.addAction('取消冻结行（当前冻结前 %d 行）' % self.project.freeze_rows,
                           lambda: self.freeze_panes(0, self.project.freeze_cols))
        else:
            menu.addAction('冻结至本行（含本行）',
                           lambda r2=row: self.freeze_panes(r2 + 1, self.project.freeze_cols))
        menu.exec_(vh.mapToGlobal(pos))

    def _ensure_corner_menu(self):
        """表格左上角（全选角）右键菜单接线（V3.7.4 修复）。

        角标按钮由 Qt 内部管理，可能在首次显示后才创建、甚至被重建；每次
        refresh_table 都检查一遍：按按钮对象判断是否已接线，换新按钮自动重连。
        """
        try:
            corner = self.table.findChild(QAbstractButton)
        except Exception:
            return
        if corner is None or corner is getattr(self, '_corner_btn', None):
            return
        self._corner_btn = corner
        corner.setToolTip('点击全选；右键可复制/粘贴/清除、删除全部数据、'
                          '全表对齐、列宽/行高自适应、取消冻结')
        corner.setContextMenuPolicy(Qt.CustomContextMenu)
        corner.customContextMenuRequested.connect(
            lambda p, w=corner: self.corner_menu(w.mapToGlobal(p)))

    def corner_menu(self, global_pos):
        """表格左上角（全选钮）右键：删除全部数据 + 整表列宽 / 行高自适应。"""
        menu = QMenu(self)
        sec = self.current_section
        menu.addAction('删除当前%s的全部数据（%d 行）' % (self.project.level_of(sec), len(sec.rows)),
                       self.clear_current_rows)
        total = sum(len(s.rows) for s in self.project.all_sections())
        menu.addAction('删除全部数据（所有%s/分部，共 %d 行）'
                       % (self.project.level_name(0), total), self.clear_all_rows)
        menu.addSeparator()
        act_row = menu.addAction('自动行高（随内容撑高）')
        act_row.setCheckable(True)
        act_row.setChecked(bool(self._row_autofit))
        act_row.triggered.connect(self.toggle_row_autofit)
        act_col = menu.addAction('自动列宽（随窗口铺满）')
        act_col.setCheckable(True)
        act_col.setChecked(bool(self._col_autofit))
        act_col.triggered.connect(self.toggle_col_autofit)
        menu.addSeparator()
        menu.addAction('列宽自适应（按内容铺满窗口）', lambda: self.fit_column_widths())
        menu.addAction('行高自适应（按内容）', lambda: self.fit_row_heights())
        menu.addAction('列宽 + 行高 全部自适应', self.fit_all)
        menu.addAction('恢复默认行高', self.reset_row_heights)
        menu.addSeparator()
        # 全表对齐（V3.2）：先全选再按选中格设置
        am = menu.addMenu('全表对齐')
        am.addAction('靠左对齐', lambda: self.align_all('left'))
        am.addAction('居中对齐', lambda: self.align_all('center'))
        am.addAction('靠右对齐', lambda: self.align_all('right'))
        am.addSeparator()
        am.addAction('恢复默认对齐', lambda: self.align_all('default'))
        menu.addSeparator()
        # V3.7.4：角标菜单补上对单元格的操作（点角标全选后，右键角标即可直接批量操作）
        menu.addAction('复制选中单元格  (Ctrl+C)', self.copy_cells)
        menu.addAction('剪切选中行  (Ctrl+X)', self.cut_rows)
        menu.addAction('粘贴（WPS / 外部数据 / 本表复制剪切）  (Ctrl+V)',
                       self.paste_from_clipboard)
        menu.addAction('清除单元格内容  (Delete)', self.delete_cells_data)
        menu.addAction('删除选中行', self.delete_rows)
        menu.addSeparator()
        menu.addAction('填充颜色…', self.fill_color_dialog)
        menu.addAction('清除填充', self.clear_fill)
        menu.addSeparator()
        # 冻结窗格（V3.2）
        if self.project.freeze_rows > 0 or self.project.freeze_cols > 0:
            menu.addAction('取消全部冻结（当前 前%d行+前%d列）'
                           % (self.project.freeze_rows, self.project.freeze_cols),
                           lambda: self.freeze_panes(0, 0))
        menu.addAction('全选表格', self.table.selectAll)
        menu.exec_(global_pos)

    # ---------------- 删除全部数据 ----------------
    def clear_current_rows(self):
        """清空当前节点下的所有计算行（保留节点本身与下级节点）。"""
        sec = self.current_section
        n = len(sec.rows)
        if n == 0:
            QMessageBox.information(self, APP_NAME, '当前%s没有数据行。'
                                    % self.project.level_of(sec))
            return
        if QMessageBox.question(self, '确认删除',
                                '确定删除「%s」下的全部 %d 行计算数据？\n\n'
                                '（只删数据行，保留节点与下级；可用 Ctrl+Z 撤销）'
                                % (sec.name, n),
                                QMessageBox.Yes | QMessageBox.No,
                                QMessageBox.No) != QMessageBox.Yes:
            return
        self.push_undo('删除全部数据')
        sec.rows.clear()
        self.project.recalc()
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('已删除「%s」的 %d 行数据' % (sec.name, n), 3000)

    def clear_all_rows(self):
        """清空整个工程的计算数据（所有单项工程/分部），节点结构保留。"""
        sections = self.project.all_sections()
        total = sum(len(s.rows) for s in sections)
        if total == 0:
            QMessageBox.information(self, APP_NAME, '当前工程没有数据行。')
            return
        if QMessageBox.question(self, '确认删除全部数据',
                                '确定删除整个工程的 %d 行计算数据？\n\n'
                                '（保留所有%s与分部结构，只清空数据行；可用 Ctrl+Z 撤销）'
                                % (total, self.project.level_name(0)),
                                QMessageBox.Yes | QMessageBox.No,
                                QMessageBox.No) != QMessageBox.Yes:
            return
        self.push_undo('删除全部数据')
        for s in sections:
            s.rows.clear()
        self.project.recalc()
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('已删除全部数据（%d 行）' % total, 3000)

    # ---------------- 行高 / 列宽 默认自适应（V2.5） ----------------
    def _on_table_resized(self):
        """表格尺寸变化（拖动分栏 / 最大化）后重排列宽，始终铺满可用宽度。"""
        if getattr(self, '_col_autofit', False):
            QTimer.singleShot(0, self._safe_auto_size)

    def _safe_auto_size(self, tries=0):
        # 延时执行时窗口可能已经关了（控件被销毁），这里兜一下。
        # 关键：PyQt5 里槽函数抛出未捕获异常会直接 qFatal 退出（用户看到的就是“闪退”），
        # 所以这里必须吞掉所有异常，只记日志。
        try:
            ok = self._auto_size_columns()
        except Exception:
            log_exception('自动列宽')
            return
        # 表格宽度还没就绪（刚打开工程 / 窗口还在布局）时，过一会儿再排一次
        if (not ok) and tries < 12 and getattr(self, '_col_autofit', False):
            QTimer.singleShot(120, lambda: self._safe_auto_size(tries + 1))

    def _col_autofit_off(self):
        if not getattr(self, '_col_autofit', False):
            return
        self._col_autofit = False
        self._set_setting('col_autofit', False)
        self.status.showMessage('已切换为手动列宽（左上角右键可重新开启“自动列宽”）', 3500)

    def toggle_col_autofit(self, checked=None):
        self._col_autofit = bool(checked)
        self._set_setting('col_autofit', self._col_autofit)
        if self._col_autofit:
            self._auto_size_columns()
            self.status.showMessage('已开启自动列宽（随窗口宽度铺满）', 3000)
        else:
            self.status.showMessage('已关闭自动列宽，可自由拖动列宽', 3000)

    def toggle_row_autofit(self, checked=None):
        self._row_autofit = bool(checked)
        self._set_setting('row_autofit', self._row_autofit)
        self._apply_row_height_mode()
        self.status.showMessage('已开启自动行高（按内容撑高）' if self._row_autofit
                                else '已关闭自动行高（统一默认行高）', 3000)

    def _auto_size_columns(self):
        """按内容算列宽，并把剩余宽度分给“计算公式”列，让表格铺满窗口。

        返回 True = 已按当前宽度排好；False = 宽度还没就绪，需要稍后重排。
        """
        self._last_autosize_ok = False
        if not getattr(self, '_col_autofit', False):
            return False
        if not hasattr(self, 'table'):
            return False
        cols = self._cols()
        if not cols or self.table.columnCount() != len(cols):
            return False
        # 预留一条竖向滚动条的宽度：否则“填满”之后滚动条一出现就多出横向滚动条
        avail = self.table.viewport().width() - 26
        if avail < 240:
            return False                        # 窗口还没布局好，等 resize 事件再来
        fm = QFontMetrics(self.table.font())
        measure = getattr(fm, 'horizontalAdvance', None) or fm.width
        # 各列的“不低于”宽度：再挤也不能窄到看不清表头与数字
        MINW = {'code': 72, 'name': 96, 'part': 76, 'unit': 58, 'value': 86,
                'remark': 80, 'no_count': 56, 'img': 90}
        widths = []
        nrows = min(self.table.rowCount(), 300)
        for j, cd in enumerate(cols):
            key = cd['key']
            if key == 'no_count':
                widths.append(MINW['no_count'])
                continue
            w = measure(cd['title']) + 26
            for i in range(nrows):
                it = self.table.item(i, j)
                if it is None:
                    continue
                for line in (it.text() or '').split('\n'):
                    if line:
                        w = max(w, measure(line) + 20)
            lo, hi = (220, 640) if key == 'formula' else (MINW.get(key, 72), 340)
            if key == 'unit':
                hi = 110
            widths.append(int(max(lo, min(hi, w))))
        total = sum(widths)
        if total < avail - 4:
            # 宽度有富余：全部给“计算公式”列，表格铺满窗口
            extra = avail - 4 - total
            k = len(cols) - 1
            for i, c in enumerate(cols):
                if c['key'] == 'formula':
                    k = i
                    break
            widths[k] += extra
        elif total > avail - 4:
            # 内容比窗口宽：按优先级压缩（名称 → 备注 → 部位 → 公式 → 编号），
            # 尽量不出横向滚动条；压到最小值还不够，就按比例再缩一档
            MINS = {'formula': 220, 'name': 90, 'part': 70, 'remark': 66,
                    'code': 72, 'unit': 54, 'value': 80, 'no_count': 52}
            target = avail - 4
            overflow = total - target
            order = ['name', 'remark', 'part', 'formula', 'code', 'value', 'unit']
            idx = {c['key']: i for i, c in enumerate(cols)}
            for key in order:
                if overflow <= 0:
                    break
                i = idx.get(key)
                if i is None:
                    continue
                lo = MINS.get(key, 72)
                can = widths[i] - lo
                if can <= 0:
                    continue
                cut = min(can, overflow)
                widths[i] -= int(cut)
                overflow -= cut
            if overflow > 0:
                # 还差一口气：所有列按“可缩余量”等比例再压一次（不压到 0）
                # 注意：这里必须保持整数，setColumnWidth 只接受 int，
                # 传 float 会抛 TypeError，而槽函数里的未捕获异常会让 PyQt5 直接 qFatal 退出（表现为闪退）
                squeezable = {i: int(widths[i] - max(36, int(MINS.get(cols[i]['key'], 48) * 0.7)))
                              for i in range(len(widths))}
                can_total = sum(v for v in squeezable.values() if v > 0)
                if can_total > 0:
                    for i, can in squeezable.items():
                        if can <= 0:
                            continue
                        cut = int(overflow * (can / can_total))
                        widths[i] = int(widths[i] - min(can, cut))
        # 兜底：全部收成合法整数，避免任何 float 漏到 setColumnWidth / setRowHeight
        widths = [max(56, int(round(w))) for w in widths]
        self._auto_sizing = True
        try:
            for j, w in enumerate(widths):
                if self.table.columnWidth(j) != w:
                    self.table.setColumnWidth(j, w)
        finally:
            self._auto_sizing = False
        self._last_autosize_ok = True
        # 布局还没稳定时算出的宽度可能多出几像素，等一拍后兜底收一次，避免横向滚动条
        QTimer.singleShot(0, self._fit_hbar)
        return True

    def _fit_hbar(self):
        """兜底：若仍出现横向滚动条，按比例把列宽收到刚好铺满（自动列宽模式下）。"""
        try:
            if not getattr(self, '_col_autofit', False):
                return
            if not hasattr(self, 'table') or self.table.columnCount() == 0:
                return
            if not self.table.horizontalScrollBar().isVisible():
                return
            cols = list(range(self.table.columnCount()))
            self._auto_sizing = True
            try:
                for _ in range(4):
                    vp = self.table.viewport().width()
                    over = sum(self.table.columnWidth(j) for j in cols) - vp + 2
                    if over <= 0:
                        return
                    idxs = [j for j in cols if self.table.columnWidth(j) > 60]
                    if not idxs:
                        return
                    per = max(1, over // len(idxs))
                    for j in idxs:
                        self.table.setColumnWidth(j, int(max(56, self.table.columnWidth(j) - per)))
            finally:
                self._auto_sizing = False
        except Exception:
            log_exception('列宽兜底')

    # ---------------- 列宽 / 行高自适应 ----------------
    def fit_column_widths(self, cols=None):
        """按内容自动列宽（表头与单元格取最长文本），并把宽度写回列定义。

        V2.5：自适应是默认状态，手动点一次“列宽自适应”只是按内容重排一次，
        不会再像旧版那样把自动列宽关掉（否则用户会觉得“点了反而不管用了”）。
        """
        if cols is None:
            # 全部列：直接走“按内容算 + 余量给公式列 + 铺满窗口”的自动算法
            if not getattr(self, '_col_autofit', False):
                self._col_autofit = True
                self._set_setting('col_autofit', True)
            self._auto_size_columns()
            if getattr(self, '_row_autofit', False):
                self._apply_row_height_mode()
            self.status.showMessage('列宽已自适应（%d 列，随窗口宽度铺满）'
                                    % self.table.columnCount(), 3000)
            return
        hh = self.table.horizontalHeader()
        fm = QFontMetrics(self.table.font())
        measure = getattr(fm, 'horizontalAdvance', None) or fm.width
        cols = list(cols)
        done = 0
        for j in cols:
            if not (0 <= j < len(self._cols())):
                continue
            cd = self._cols()[j]
            w = measure(cd['title']) + 30
            for i in range(self.table.rowCount()):
                it = self.table.item(i, j)
                if it is None:
                    continue
                for line in (it.text() or '').split('\n'):
                    if line:
                        w = max(w, measure(line) + 24)
            w = max(56, min(460, w))
            hh.setSectionResizeMode(j, QHeaderView.Interactive)
            self.table.setColumnWidth(j, w)
            cd['width'] = w
            done += 1
        self._dirty = True
        if getattr(self, '_row_autofit', False):
            self._apply_row_height_mode()
        self.status.showMessage('列宽已自适应（%d 列，已切换为手动列宽）' % done, 3000)

    def fit_row_heights(self, rows=None):
        """按内容自动撑高行，长公式/长备注换行完整显示；rows=None 表示全部行。"""
        self.table.setWordWrap(True)
        if rows is None:
            self._row_autofit = True
            self._set_setting('row_autofit', True)
            self.table.resizeRowsToContents()
            rows = list(range(self.table.rowCount()))
        else:
            rows = [r for r in rows if 0 <= r < self.table.rowCount()]
            for r in rows:
                self.table.resizeRowToContents(r)
        for r in rows:
            self.table.setRowHeight(r, max(30, min(200, self.table.rowHeight(r))))
        if getattr(self, 'frozen', None) is not None:
            self.frozen.sync_heights()
        self.status.showMessage('行高已自适应（%d 行）' % len(rows), 3000)

    def reset_row_heights(self):
        """取消自动换行，恢复统一默认行高。"""
        self._row_autofit = False
        self._set_setting('row_autofit', False)
        self.table.setWordWrap(False)
        for i in range(self.table.rowCount()):
            self.table.setRowHeight(i, 34)
        if getattr(self, 'frozen', None) is not None:
            self.frozen.sync_heights()
        self.status.showMessage('已恢复默认行高', 3000)

    def set_row_height_dialog(self, rows=None):
        """输入具体像素值设置行高（手动设定会关闭自动行高，避免被自适应覆盖）。"""
        if rows is None:
            sel = sorted({i.row() for i in self.table.selectionModel().selectedIndexes()})
            cur = self.table.currentRow()
            rows = sel if sel else ([cur] if cur >= 0 else [])
        rows = [r for r in rows if 0 <= r < self.table.rowCount()]
        if not rows:
            QMessageBox.information(self, APP_NAME, '请先选中要设置行高的行。')
            return
        sample = self.table.rowHeight(rows[0]) or 34
        val, ok = QInputDialog.getInt(self, '设置行高', '行高（像素，18–300）：',
                                      sample, 18, 300, 1)
        if not ok:
            return
        self.push_undo('设置行高')
        self._row_autofit = False
        self._set_setting('row_autofit', False)
        self.table.setWordWrap(False)
        for r in rows:
            self.table.setRowHeight(r, val)
        if getattr(self, 'frozen', None) is not None:
            self.frozen.sync_heights()
        self._dirty = True
        self.status.showMessage('已设置 %d 行的行高为 %d 像素' % (len(rows), val), 3000)

    def set_column_width_dialog(self, cols=None):
        """输入具体像素值设置列宽，并写回列定义（打印/导出同步）。"""
        if cols is None:
            sel = sorted({i.column() for i in self.table.selectionModel().selectedIndexes()})
            cur = self.table.currentColumn()
            cols = sel if sel else ([cur] if cur >= 0 else [])
        cols = [c for c in cols if 0 <= c < self.table.columnCount()]
        if not cols:
            QMessageBox.information(self, APP_NAME, '请先选中要设置列宽的列。')
            return
        sample = self.table.columnWidth(cols[0]) or 100
        val, ok = QInputDialog.getInt(self, '设置列宽', '列宽（像素，30–600）：',
                                      sample, 30, 600, 1)
        if not ok:
            return
        self.push_undo('设置列宽')
        # 手动设定后关闭自动列宽，否则刷新/缩放时会被“自动铺满”覆盖
        self._col_autofit = False
        self._set_setting('col_autofit', False)
        for c in cols:
            self.table.horizontalHeader().setSectionResizeMode(c, QHeaderView.Interactive)
            self.table.setColumnWidth(c, val)
        try:
            self._sync_col_widths_to_model()
        except Exception:
            log_exception('列宽写回列定义')
        self._dirty = True
        self.status.showMessage('已设置 %d 列的列宽为 %d 像素' % (len(cols), val), 3000)

    def fit_all(self):
        self.fit_column_widths()
        self.fit_row_heights()

    def _sync_col_widths_to_model(self):
        """把界面当前列宽写回列定义：打印 / 预览 / 导出 Excel 都用同一套宽度。"""
        table = getattr(self, 'table', None)
        if table is None or not hasattr(self, 'project'):
            return
        for j, cd in enumerate(self._cols()):
            if j >= table.columnCount():
                break
            w = int(table.columnWidth(j))
            if w > 0 and cd.get('width') != w:
                cd['width'] = w

    def _on_col_width_changed(self, *_args):
        """列宽变化后：写回列定义供打印使用，并按需重排自动行高。

        V3.6.0：用户手动拖动表头分隔线即视为切换到手动列宽，避免下一次
        刷新/新增列时又按内容自动重排，把调好的宽度全部改掉。
        """
        if getattr(self, '_loading', False) or getattr(self, '_auto_sizing', False):
            return
        if getattr(self, '_col_autofit', False):
            self._col_autofit = False
            self._set_setting('col_autofit', False)
        try:
            self._sync_col_widths_to_model()
        except Exception:
            log_exception('列宽写回列定义')
        if not getattr(self, '_row_autofit', False):
            return
        if getattr(self, '_row_refit_pending', False):
            return
        self._row_refit_pending = True
        QTimer.singleShot(90, self._refit_rows_delayed)

    def _refit_rows_delayed(self):
        self._row_refit_pending = False
        try:
            if getattr(self, '_row_autofit', False) and hasattr(self, 'table'):
                self._apply_row_height_mode()
        except Exception:
            log_exception('列宽变化后重排行高')

    def _apply_row_height_mode(self):
        """刷新表格时按当前行高模式还原（自适应 / 默认 34px）。"""
        if getattr(self, '_row_autofit', False):
            self.table.setWordWrap(True)
            self.table.resizeRowsToContents()
            for i in range(self.table.rowCount()):
                self.table.setRowHeight(i, max(30, min(200, self.table.rowHeight(i))))
        else:
            self.table.setWordWrap(False)
            for i in range(self.table.rowCount()):
                self.table.setRowHeight(i, 34)

    def header_menu(self, pos):
        """表头右键：列的增删。"""
        h = self.table.horizontalHeader()
        col = h.logicalIndexAt(pos)
        menu = QMenu(self)
        menu.addAction('在左侧添加列', lambda: self.add_column(col))
        menu.addAction('在右侧添加列', lambda: self.add_column(col + 1))
        if col >= 0:
            menu.addAction('设置本列列宽…', lambda c=col: self.set_column_width_dialog([c]))
            cd = self._cols()[col]
            menu.addAction(f'整列填充颜色「{cd["title"]}」…',
                           lambda c=col: self.fill_color_dialog('col', c))
            menu.addAction(f'清除「{cd["title"]}」整列填充',
                           lambda c=col: self.apply_fill('', 'col', c))
            menu.addAction(f'整列转半角「{cd["title"]}」（全角→半角）',
                           lambda c=col: self.narrow_column(c))
            menu.addAction(f'本列列宽自适应「{cd["title"]}」',
                           lambda c=col: self.fit_column_widths([c]))
            menu.addSeparator()
            menu.addAction(f'重命名列「{cd["title"]}」', lambda: self.rename_column(col))
            menu.addSeparator()
            menu.addAction(f'删除列「{cd["title"]}」', lambda: self.delete_column(col))
            menu.addSeparator()
            # 整列对齐（V3.2）
            am = menu.addMenu(f'整列对齐「{cd["title"]}」')
            am.addAction('靠左对齐', lambda c2=col: self.column_align(c2, 'left'))
            am.addAction('居中对齐', lambda c2=col: self.column_align(c2, 'center'))
            am.addAction('靠右对齐', lambda c2=col: self.column_align(c2, 'right'))
            am.addSeparator()
            am.addAction('恢复默认对齐', lambda c2=col: self.column_align(c2, 'default'))
        # 冻结窗格（V3.2）：WPS 同款，滚动时冻结列保持可见
        if self.project.freeze_cols > 0:
            menu.addAction('取消冻结列（当前冻结前 %d 列）' % self.project.freeze_cols,
                           lambda: self.freeze_panes(self.project.freeze_rows, 0))
        elif col >= 0:
            menu.addAction('冻结至本列（含本列）',
                           lambda c2=col: self.freeze_panes(self.project.freeze_rows, c2 + 1))
        menu.exec_(h.mapToGlobal(pos))

    def narrow_column(self, col):
        """表头右键“整列转半角”：该列（全工程所有分部）全角数字/字母/标点
        转半角并合并连续空格。公式/不计/工程量列跳过——公式里的全角括号
        是注释语法，转半角会改变语义。"""
        from ui_import import narrow_width
        if not (0 <= col < len(self._cols())):
            return
        cd = self._cols()[col]
        key = cd['key']
        if key in ('no_count', 'formula', 'value'):
            QMessageBox.information(self, APP_NAME,
                                    '「%s」列不能转半角：公式/工程量里的全角括号是注释语法，'
                                    '转半角会改变计算结果。' % cd['title'])
            return
        self.push_undo('整列转半角')
        n = 0
        for sec in self.project.all_sections():
            for row in sec.rows:
                if hasattr(row, key):
                    old = str(getattr(row, key, '') or '')
                else:
                    old = str((row.custom or {}).get(key, ''))
                new = narrow_width(old)
                if new != old:
                    if hasattr(row, key):
                        setattr(row, key, new)
                    else:
                        row.custom[key] = new
                    n += 1
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('已将「%s」列 %d 个单元格转为半角（Ctrl+Z 可撤销）' % (cd['title'], n), 5000)

    def _visual_col_order(self):
        """按表头当前的视觉顺序返回本表列 key 列表。

        V5.1：用户在表头拖动过列时，视觉顺序与模型顺序可能不同；
        插入新列要以「用户看到的位置」为准，所以先取视觉顺序。
        """
        cols = self._cols()
        hh = self.table.horizontalHeader()
        out = []
        for vis in range(hh.count()):
            lg = hh.logicalIndex(vis)
            if 0 <= lg < len(cols):
                out.append(str(cols[lg].get('key', '')))
        return out

    def _visual_index_of(self, logical):
        """逻辑列号 → 表头上的视觉位置（拖过列时两者不一致）。"""
        try:
            hh = self.table.horizontalHeader()
            if 0 <= logical < hh.count():
                return hh.visualIndex(logical)
        except Exception:
            pass
        return int(logical or 0)

    def _sync_visual_order(self):
        """让表头的视觉顺序与模型列序一致（插入 / 删除列后调用）。"""
        try:
            hh = self.table.horizontalHeader()
            for i in range(hh.count()):
                if hh.logicalIndex(i) != i:
                    hh.moveSection(hh.visualIndex(i), i)
        except Exception:
            pass

    def _add_local_columns(self, n, name, visual=None):
        """V3.9.3：把新列加到「当前计算书/明细表」自己身上。

        老逻辑写 project.columns → 同一单项工程下所有表都跟着加列，
        与用户「只加到当前表」的要求不符。新逻辑写当前分部的
        extra_columns（随工程保存、复制节点带走、只参与本表运算）。

        V5.1：visual 不为空时，新列插到表头的第 visual 个位置
        （明细子目自由插入列）；为空则沿用老规矩（附加列插在「工程量」后）。
        返回新列的列定义列表（供对话框即时刷新列表用），失败返回 None。
        """
        sec = getattr(self, 'current_section', None)
        if sec is None:
            QMessageBox.information(self, APP_NAME, '请先选中一张计算书 / 明细表，再添加列。')
            return None
        if not isinstance(getattr(sec, 'extra_columns', None), list):
            sec.extra_columns = []
        used = set(str(c.get('title', '')).strip() for c in self._cols())
        made = []
        # V5.1：本表已有自定义列序 → 新列按用户看到的位置插进去；
        # 没有就先按当前视觉顺序把列序固定下来。
        order = list(getattr(sec, 'col_order', None) or [])
        idx = None
        if visual is not None:
            if not order:
                order = self._visual_col_order()
            idx = max(0, min(int(visual), len(order)))
        for i in range(n):
            key = 'c_' + uuid.uuid4().hex[:8]
            base = name if n == 1 else '%s%d' % (name, i + 1)
            title, k = base, 2
            while title in used:              # 避开项目列 / 本表已附加的同名列
                title = '%s%d' % (base, k)
                k += 1
            used.add(title)
            cd = {'key': key, 'title': title, 'width': 120,
                  'builtin': False, 'align': 'center'}
            sec.extra_columns.append(cd)
            made.append(cd)
            if idx is not None:
                order.insert(idx, key)
                idx += 1
        if idx is not None:
            sec.col_order = order
        elif order:                     # 本表已有列序 → 新列追加到末尾
            for cd in made:
                order.append(cd['key'])
            sec.col_order = order
        return made

    def add_column(self, index):
        cap = MAX_COLS - len(self._cols())
        if cap <= 0:
            QMessageBox.information(self, APP_NAME,
                                    '已达到最大列数（%d 列），无法继续添加。' % MAX_COLS)
            return
        # V3.7.3：先问一次添加几列（记住上次值，与 WPS 插入列一致）
        n = self._ask_insert_count('添加列', 'add_cols_count', cap)
        if n <= 0:
            return
        name, ok = QInputDialog.getText(self, '添加列', '列名称：', QLineEdit.Normal, '新列')
        if not ok or not name.strip():
            return
        name = name.strip()
        self.push_undo('添加列')
        sec = self.current_section
        old_letters = column_letters(self._cols())
        # V5.1：按用户指定的位置插入（表头右键「在左侧 / 右侧添加列」）
        vis = self._visual_index_of(index)
        made = self._add_local_columns(n, name, visual=vis)
        if not made:
            return
        # 列位置变了 → 本分部公式里的单元格地址要跟着改
        self.project.remap_section_letters(sec, old_letters)
        self.project.recalc()
        self.refresh_table()
        self._sync_visual_order()
        self._dirty = True
        tip = '已在本表「%s」添加 %d 列（其它计算书 / 明细表不受影响）' % (
            getattr(self.current_section, 'name', ''), n) if n > 1 else \
              '已在本表「%s」添加列「%s」（其它计算书 / 明细表不受影响）' % (
                  getattr(self.current_section, 'name', ''), made[0]['title'])
        self.status.showMessage(tip, 4000)

    def _col_display_title(self, cd):
        """列的显示标题：当前分部有覆盖名就用覆盖名，否则用项目级标题。"""
        ov = getattr(getattr(self, 'current_section', None), 'col_titles', None)
        if ov:
            return ov.get(cd['key']) or cd['title']
        return cd['title']

    def rename_column(self, col):
        cd = self._cols()[col]
        name, ok = QInputDialog.getText(self, '重命名列', '列名称：', QLineEdit.Normal,
                                        self._col_display_title(cd))
        if not (ok and name.strip()):
            return
        name = name.strip()
        sec = getattr(self, 'current_section', None)
        is_book = sec is not None and sec in (self.project.books or [])
        scope = 'all'
        if sec is not None and not is_book:
            # V3.7.9：普通分部里改名时问一次范围——明细表可以单独设置列名
            box = QMessageBox(QMessageBox.Question, '重命名列',
                              '列「%s」改名为「%s」，应用到哪个范围？'
                              % (cd['title'], name), parent=self)
            b_sec = box.addButton('仅本分部「%s」' % sec.name, QMessageBox.AcceptRole)
            b_all = box.addButton('整个项目', QMessageBox.ActionRole)
            b_cancel = box.addButton('取消', QMessageBox.RejectRole)
            box.exec_()
            picked = box.clickedButton()
            if picked not in (b_sec, b_all):
                return
            scope = 'sec' if picked is b_sec else 'all'
        elif sec is not None:
            box = QMessageBox(QMessageBox.Question, '重命名列',
                              '列「%s」改名为「%s」？将应用到整个项目。'
                              % (cd['title'], name), parent=self)
            b_all = box.addButton('整个项目', QMessageBox.AcceptRole)
            box.addButton('取消', QMessageBox.RejectRole)
            box.exec_()
            if box.clickedButton() is not b_all:
                return
        self.push_undo('重命名列')
        if scope == 'sec':
            if not hasattr(sec, 'col_titles'):
                sec.col_titles = {}
            sec.col_titles[cd['key']] = name
            self.status.showMessage('已只把本分部的列改名为「%s」'
                                    '（其他分部与项目级列名不变）' % name, 4000)
        else:
            cd['title'] = name
        self.refresh_table()
        self._dirty = True

    def delete_column(self, col):
        cd = self._cols()[col]
        # V3.9.3：只允许删本表自己新增的列；项目级默认列删了会影响全部表，
        # 如需调整默认列请到「项目选项 → 数据列定义」统一改。
        if cd not in (getattr(self.current_section, 'extra_columns', None) or []):
            QMessageBox.information(self, APP_NAME,
                                    '「%s」是项目级默认列，不能在单张表里删除。' % cd['title'])
            return
        if QMessageBox.question(self, '确认删除',
                                f'确定删除本表列「{cd["title"]}」？该列在本表的数据也会删除。',
                                QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        key = cd['key']
        sec = self.current_section
        old_letters = column_letters(self._cols())
        self.push_undo('删除列')
        for row in sec.rows:   # 只清本表数据
            row.custom.pop(key, None)
        sec.extra_columns.remove(cd)
        # V5.1：列序里去掉这一列
        order = list(getattr(sec, 'col_order', None) or [])
        if key in order:
            order.remove(key)
            sec.col_order = order
        # 列位置变了 → 公式里的地址要跟着改（被删列的旧地址变成 #REF!）
        self.project.remap_section_letters(sec, old_letters, removed=(key,))
        self.project.recalc()
        self.refresh_table()
        self._sync_visual_order()
        self._dirty = True

    def insert_total_row(self, *args):
        """插入合计行：在当前行（或选中区）的下面插一行小计。

        V3.7.9：原来一律插到本分部末尾，用户要的是「插到当前行」。
        V5.1：改成插在当前行下面——汇总自上一个合计行（或分部开头）
        以来到当前行为止的普通行（不计行不参与，合计行本身也不重复计）。
        """
        sec = self.current_section
        # 位置：选中了多行就插在最后一行下面，否则插在当前行下面
        sel = self.table.selectionModel().selectedRows()
        if sel:
            idx = max(r.row() for r in sel) + 1
        else:
            cur = self.table.currentRow()
            idx = (cur + 1) if cur >= 0 else len(sec.rows)
        idx = max(0, min(idx, len(sec.rows)))
        self.push_undo('插入合计行')
        r = Row()
        r.total_row = True
        r.name = '合计'
        # 单位跟着上一行，合计行的工程量小数位才和被汇总的行一致
        if idx > 0:
            r.unit = getattr(sec.rows[idx - 1], 'unit', '') or ''
        sec.rows.insert(idx, r)
        self.project.recalc()
        self.refresh_table()
        try:
            self.table.setCurrentCell(idx, 0)
        except Exception:
            pass
        self._dirty = True
        self.status.showMessage(
            '已在第 %d 行插入合计行（汇总本段工程量，可用 Ctrl+Z 撤销）'
            % (idx + 1), 4000)

    def toggle_no_count(self):
        sel = self.table.selectionModel().selectedRows()
        if not sel:
            sel = [self.table.model().index(self.table.currentRow(), 0)] if self.table.currentRow() >= 0 else []
        if not sel:
            self.status.showMessage('请先选中要标记的行', 2500)
            return
        self.push_undo('标记不计')
        for idx in sel:
            if idx.row() < len(self.current_section.rows):
                r = self.current_section.rows[idx.row()]
                r.no_count = not r.no_count
        self.project.recalc()
        self.refresh_table()
        self._dirty = True

    def find_replace(self):
        """查找（Ctrl+F）：按编号/项目名称/单位/部位等定位到具体行。"""
        dlg = getattr(self, '_find_dlg', None)
        if dlg is None:
            dlg = FindDialog(self)
            self._find_dlg = dlg
        dlg.show()
        dlg.raise_()
        dlg.activateWindow()
        if dlg.kw.text().strip():
            dlg._invalidate()
        dlg.kw.setFocus()
        dlg.kw.selectAll()

    def goto_cell(self, sec, row_index, key, kw=''):
        """把工作区定位到某个分部的某一行某一列（查找/定位共用）。"""
        if sec is None:
            return
        if sec is not self.current_section:
            self.select_section(sec)
        else:
            self.refresh_table()
        if not (0 <= row_index < self.table.rowCount()):
            return
        col = 0
        for j, cd in enumerate(self._cols()):
            if cd['key'] == key:
                col = j
                break
        self.table.setCurrentCell(row_index, col)
        it = self.table.item(row_index, col)
        if it is not None:
            self.table.scrollToItem(it, QAbstractItemView.PositionAtCenter)
        self.table.setFocus()
        self.status.showMessage('已定位到「%s」第 %d 行%s'
                                % (sec.name, row_index + 1,
                                   ('：' + kw) if kw else ''), 4000)

    # ---------------- 填充颜色（整行 / 整列 / 单元格） ----------------
    def fill_color_dialog(self, scope=None, col=None):
        """给选中的整行、整列或单元格设置底色。col 指定整列时的列号（表头右键用）。"""
        if col is None and self.table.currentRow() < 0:
            QMessageBox.information(self, APP_NAME, '请先在表格里选中要填充的行、列或单元格。')
            return
        if scope is None:
            idxs = self.table.selectedIndexes()
            ncol = max(1, self.table.columnCount())
            rows = {i.row() for i in idxs}
            scope = 'row' if (idxs and len(rows) == 1 and len(idxs) >= ncol) else 'cell'
        dlg = FillColorDialog(self, scope=scope, color=getattr(self, '_last_fill', ''))
        if dlg.exec_() != QDialog.Accepted:
            return
        self._last_fill = dlg.color
        self.apply_fill(dlg.color, dlg.current_scope(), col=col)

    def apply_fill(self, color, scope, col=None):
        """按范围写入填充色；color 为空串表示清除。"""
        sel = self.table.selectedIndexes()
        rows = sorted({i.row() for i in sel})
        if not rows:
            rows = [self.table.currentRow()]
        sec = self.current_section
        self.push_undo()
        cnt = 0
        if scope == 'row':
            for r in rows:
                if 0 <= r < len(sec.rows):
                    sec.rows[r].fill = color or ''
                    if color:
                        sec.rows[r].cell_fill.clear()   # 整行统一着色时清掉零散单元格色
                    cnt += 1
        elif scope == 'col':
            c = col if col is not None else self.table.currentColumn()
            if 0 <= c < len(self._cols()):
                cd = self._cols()[c]
                cd['fill'] = color or ''
                for s in self.project.all_sections():
                    for r in s.rows:
                        (r.cell_fill or {}).pop(cd['key'], None)
                cnt = 1
        else:
            cols = sorted({i.column() for i in sel}) or [self.table.currentColumn()]
            for r in rows:
                if not (0 <= r < len(sec.rows)):
                    continue
                for c in cols:
                    key = self.col_key(c)
                    if not key:
                        continue
                    if color:
                        sec.rows[r].cell_fill[key] = color
                    else:
                        sec.rows[r].cell_fill.pop(key, None)
                    cnt += 1
        self.refresh_table()
        self._dirty = True
        where = {'row': '整行', 'col': '整列', 'cell': '单元格'}.get(scope, '区域')
        self.status.showMessage(('已填充%s %d 处：%s' % (where, cnt, color))
                                if color else ('已清除%s填充' % where), 3000)

    def clear_fill(self):
        """按当前选择自动判断清除范围：整行 → 整列 → 单元格。"""
        idxs = self.table.selectedIndexes()
        ncol = max(1, self.table.columnCount())
        rows = {i.row() for i in idxs}
        cols = {i.column() for i in idxs}
        if idxs and len(cols) >= ncol:
            self.apply_fill('', 'row')
        elif idxs and len(cols) == 1 and len(rows) > 1:
            self.apply_fill('', 'col')
        else:
            self.apply_fill('', 'cell')

    # ---------------- 单元格字体（V2.9.1） ----------------
    def _apply_item_font(self, item, row, key):
        """把 row.cell_font[key] 里的字体属性应用到表格项。"""
        spec = (getattr(row, 'cell_font', None) or {}).get(key)
        if not spec:
            return
        font = QFont(spec.get('family') or self.table.font().family())
        ps = int(spec.get('size') or 0)
        if ps > 0:
            font.setPointSize(ps)
        font.setBold(bool(spec.get('bold')))
        font.setItalic(bool(spec.get('italic')))
        font.setUnderline(bool(spec.get('underline')))
        font.setStrikeOut(bool(spec.get('strikeout')))
        item.setFont(font)
        color = spec.get('color')
        if color:
            item.setForeground(QColor(color))

    def _apply_item_align(self, item, row, key):
        """把 row.cell_align[key] 里的对齐方式应用到表格项（V3.1）。"""
        a = (getattr(row, 'cell_align', None) or {}).get(key)
        if not a:
            return
        h = {'left': Qt.AlignLeft, 'center': Qt.AlignHCenter,
             'right': Qt.AlignRight}.get(a)
        if h is not None:
            item.setTextAlignment(h | Qt.AlignVCenter)

    def _font_target_cells(self):
        """当前选中的目标格子：[(行对象, 列key, 行号, 列号)]，跳过“不计”列。"""
        idxs = self.table.selectedIndexes()
        sec = self.current_section
        cells = []
        for i in idxs:
            r, c = i.row(), i.column()
            key = self.col_key(c)
            if not key or key == 'no_count':
                continue
            if 0 <= r < len(sec.rows):
                cells.append((sec.rows[r], key, r, c))
        return cells

    def cell_font_setup(self):
        """右键“单元格字体…”：给选中单元格设字体、字号、加粗、斜体、下划线、删除线。"""
        cells = self._font_target_cells()
        if not cells:
            QMessageBox.information(self, APP_NAME, '请先选中要设置字体的单元格。')
            return
        spec0 = ((cells[0][0].cell_font or {}).get(cells[0][1])) or {}
        base = self.table.font()
        dlg = QDialog(self)
        dlg.setWindowTitle('单元格字体（选中 %d 格）' % len(cells))
        v = QVBoxLayout(dlg)
        form = QFormLayout()
        fam = QComboBox()
        from PyQt5.QtGui import QFontDatabase
        families = QFontDatabase().families()
        fam.addItems(families)
        fam.setEditable(True)
        fam.setInsertPolicy(QComboBox.NoInsert)
        fam.setCurrentText(spec0.get('family') or base.family())
        size = QSpinBox()
        size.setRange(6, 24)
        size.setValue(int(spec0.get('size') or (base.pointSize() if base.pointSize() > 0 else 10)))
        form.addRow('字体：', fam)
        form.addRow('大小：', size)
        checks = QHBoxLayout()
        ck_bold = QCheckBox('加粗')
        ck_italic = QCheckBox('斜体')
        ck_under = QCheckBox('下划线')
        ck_strike = QCheckBox('删除线')
        for ck, k in ((ck_bold, 'bold'), (ck_italic, 'italic'),
                      (ck_under, 'underline'), (ck_strike, 'strikeout')):
            ck.setChecked(bool(spec0.get(k)))
            checks.addWidget(ck)
        checks.addStretch(1)
        form.addRow(checks)
        v.addLayout(form)
        preview = QLabel('预览  123.45  挖基坑  A-001')
        preview.setAlignment(Qt.AlignCenter)
        preview.setStyleSheet('padding:8px; background:#fff; border:1px solid #cfd4da;')

        def do_preview():
            f = QFont(fam.currentText())
            f.setPointSize(size.value())
            f.setBold(ck_bold.isChecked())
            f.setItalic(ck_italic.isChecked())
            f.setUnderline(ck_under.isChecked())
            f.setStrikeOut(ck_strike.isChecked())
            preview.setFont(f)

        for w in (fam, size, ck_bold, ck_italic, ck_under, ck_strike):
            if hasattr(w, 'currentIndexChanged'):
                try:
                    w.currentIndexChanged.connect(do_preview)
                except TypeError:
                    pass
            if hasattr(w, 'valueChanged'):
                w.valueChanged.connect(do_preview)
            if hasattr(w, 'stateChanged'):
                w.stateChanged.connect(do_preview)
        fam.lineEdit().textChanged.connect(do_preview)
        do_preview()
        v.addWidget(preview)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText('确定')
        bb.button(QDialogButtonBox.Cancel).setText('取消')
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        v.addWidget(bb)
        if dlg.exec_() != QDialog.Accepted:
            return
        family = fam.currentText().strip()
        if not family:
            return
        self.push_undo('单元格字体')
        n = 0
        for row, key, r, c in cells:
            row.cell_font[key] = {
                'family': family, 'size': int(size.value()),
                'bold': ck_bold.isChecked(), 'italic': ck_italic.isChecked(),
                'underline': ck_under.isChecked(), 'strikeout': ck_strike.isChecked(),
                'color': (row.cell_font.get(key) or {}).get('color', ''),
            }
            n += 1
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('已设置 %d 个单元格的字体：%s %d 号'
                                % (n, family, int(size.value())), 4000)

    def cell_font_color(self):
        """右键“单元格字体颜色…”：给选中单元格的文字设颜色。"""
        cells = self._font_target_cells()
        if not cells:
            QMessageBox.information(self, APP_NAME, '请先选中要设置字体颜色的单元格。')
            return
        spec0 = ((cells[0][0].cell_font or {}).get(cells[0][1])) or {}
        init = QColor(spec0.get('color') or '#000000')
        color = QColorDialog.getColor(init, self, '单元格字体颜色')
        if not color.isValid():
            return
        self.push_undo('单元格字体颜色')
        n = 0
        for row, key, r, c in cells:
            spec = row.cell_font.setdefault(key, {})
            spec['color'] = color.name()
            n += 1
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('已设置 %d 个单元格的字体颜色：%s' % (n, color.name()), 4000)

    def cell_font_clear(self):
        """右键“清除单元格字体”：恢复默认字体与颜色。"""
        cells = self._font_target_cells()
        if not cells:
            QMessageBox.information(self, APP_NAME, '请先选中要清除字体的单元格。')
            return
        self.push_undo('清除单元格字体')
        n = 0
        for row, key, r, c in cells:
            if (row.cell_font or {}).pop(key, None) is not None:
                n += 1
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('已清除 %d 个单元格的字体设置' % n, 4000)

    # ---------------- 单元格对齐（V3.1） ----------------
    def cell_align_set(self, align):
        """右键“单元格对齐”：'left'/'center'/'right'，'default' 表示恢复默认。"""
        cells = self._font_target_cells()
        if not cells:
            QMessageBox.information(self, APP_NAME, '请先选中要设置对齐的单元格。')
            return
        name = {'left': '靠左', 'center': '居中', 'right': '靠右',
                'default': '默认'}.get(align, align)
        self.push_undo('单元格对齐')
        n = 0
        for row, key, r, c in cells:
            if getattr(row, 'cell_align', None) is None:
                row.cell_align = {}
            if align == 'default':
                (row.cell_align or {}).pop(key, None)
            else:
                row.cell_align[key] = align
            n += 1
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('已设置 %d 个单元格对齐方式：%s' % (n, name), 4000)

    def _after_cell_editor_closed(self):
        """单元格编辑结束（V3.2）：恢复冻结镜像并同步被编辑格内容。

        V3.5.0：筛选生效时重新判定隐藏行，编辑后立即生效，不再要刷新一次。
        """
        if getattr(self, '_filter', None):
            self._apply_filter()
        if getattr(self, 'frozen', None) is None:
            return
        r, c = self.table.currentRow(), self.table.currentColumn()
        if r >= 0 and c >= 0:
            self.frozen.patch_cell(r, c)
        self.frozen.show_after_edit()

    def column_align(self, col, align):
        """列头右键“整列对齐”：当前分部该列全部行（不含“不计”列）。"""
        if not (0 <= col < len(self._cols())):
            return
        key = self._cols()[col]['key']
        if key == 'no_count':
            QMessageBox.information(self, APP_NAME, '「不计」列不能设置对齐。')
            return
        name = {'left': '靠左', 'center': '居中', 'right': '靠右',
                'default': '默认'}.get(align, align)
        self.push_undo('整列对齐')
        n = 0
        for row in self.current_section.rows:
            if getattr(row, 'cell_align', None) is None:
                row.cell_align = {}
            if align == 'default':
                (row.cell_align or {}).pop(key, None)
            else:
                row.cell_align[key] = align
            n += 1
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('整列对齐已设置：%s（%d 格）' % (name, n), 4000)

    def align_all(self, align):
        """左上角右键“全表对齐”：全选后按选中格设置（等效整表）。"""
        self.table.selectAll()
        self.cell_align_set(align)

    def freeze_panes(self, rows, cols):
        """冻结窗格（V3.2）：锁定前 rows 行 / cols 列，随工程保存。"""
        rows = max(0, int(rows))
        cols = max(0, int(cols))
        self.project.freeze_rows = rows
        self.project.freeze_cols = cols
        self.frozen.set_freeze(rows, cols)
        self._dirty = True
        parts = []
        if rows:
            parts.append('前 %d 行' % rows)
        if cols:
            parts.append('前 %d 列' % cols)
        self.status.showMessage('冻结窗格：%s' % ('+'.join(parts) if parts else '已全部取消'),
                                4000)

    def narrow_cells(self):
        """右键“选中单元格转半角”：全角数字/字母/标点转半角（公式列除外，
        公式里的全角括号是注释语法，转半角会改变语义）。"""
        from ui_import import narrow_width
        idxs = self.table.selectedIndexes()
        sec = self.current_section
        cols = self._cols()
        targets = []
        for i in idxs:
            r, c = i.row(), i.column()
            if not (0 <= r < len(sec.rows)) or not (0 <= c < len(cols)):
                continue
            key = cols[c]['key']
            if key in ('no_count', 'formula', 'value'):
                continue
            targets.append((sec.rows[r], key))
        if not targets:
            QMessageBox.information(self, APP_NAME, '请先选中要转半角的单元格。')
            return
        self.push_undo('单元格转半角')
        n = 0
        for row, key in targets:
            if hasattr(row, key):
                old = str(getattr(row, key) or '')
            else:
                old = str((row.custom or {}).get(key, ''))
            new = narrow_width(old)
            if new != old:
                if hasattr(row, key):
                    setattr(row, key, new)
                else:
                    row.custom[key] = new
                n += 1
        if n:
            self.refresh_table()
            self._dirty = True
        self.status.showMessage('已把 %d 个单元格的文字转为半角' % n, 4000)

    # ---------------- 工具条补充功能 ----------------
    def show_recent(self):
        """显示最近打开的工程列表（底部带“清除最近打开列表”）。"""
        if not self.recent:
            QMessageBox.information(self, APP_NAME, '暂无最近打开的工程。')
            return
        menu = QMenu(self)
        for path in self.recent:
            menu.addAction(os.path.basename(path), lambda p=path: self.open_project(p))
        menu.addSeparator()
        menu.addAction('清除最近打开列表', self.clear_recent)
        menu.exec_(self.cursor().pos())

    def clear_recent(self):
        """清空最近打开列表并持久化。"""
        n = len(self.recent)
        if n == 0:
            return
        self.recent = []
        self._set_setting('recent', [])
        self.update_recent_menu()
        self.status.showMessage('已清除最近打开列表（%d 条）' % n, 3000)

    def choose_backup_dir(self):
        """选择自动保存备份目录。"""
        d = QFileDialog.getExistingDirectory(self, '选择备份目录', self.autosave_dir or '')
        if d:
            self.autosave_dir = d
            self.settings.setValue('autosave_dir', d)
            self.reset_autosave_timer()
            self.status.showMessage('备份目录已设为：' + d, 4000)

    def copy_rows(self, *args):
        """把选中行按 TSV 复制到剪贴板（按表头视觉顺序，V3.4）。"""
        rows = sorted({idx.row() for idx in self.table.selectedIndexes()})
        if not rows:
            return
        cols = self._cols()
        vis_order = self.visual_col_order()
        lines = []
        for r in rows:
            if r < len(self.current_section.rows):
                row = self.current_section.rows[r]
                vals = [self.cell_text_for(row, cols[c]['key'])
                        for c in vis_order]
                lines.append('\t'.join(vals))
        QApplication.clipboard().setText('\n'.join(lines))
        self.status.showMessage(f'已复制 {len(lines)} 行', 2500)

    def cut_rows(self, *args):
        """剪切：整行选择才删整行（移动）；部分单元格只清空数据，绝不删行。

        V3.4 修复：以往框选某列多个单元格按 Ctrl+X 会把这些行整行剪掉，
        现在按“是否选中全部列”判断——只有整行才删除行结构。
        """
        idxs = self.table.selectedIndexes()
        if not idxs:
            return
        rows = sorted({idx.row() for idx in idxs}, reverse=True)
        sel_cols = {idx.column() for idx in idxs}
        n_col = len(self._cols())
        full_rows = (len(sel_cols) == n_col)
        # 先把数据写入剪贴板（结构化整行 / 普通框选 TSV）
        self.copy_cells(cut=True)
        if full_rows:
            self.push_undo('剪切行')
            for r in rows:
                if r < len(self.current_section.rows):
                    del self.current_section.rows[r]
            self.project.recalc()
            self.refresh_table()
            self._dirty = True
            self.status.showMessage(f'已剪切 {len(rows)} 行', 2500)
        else:
            # 仅部分单元格：复制后清空内容，保留行与其他列的数据
            self.push_undo('剪切单元格')
            self.delete_cells_data(record_undo=False)
            self.status.showMessage(
                '已剪切 %d 个单元格（未删除整行）' % len(idxs), 2500)

    # ---------------- 复制 / 拖动填充 / 格式刷 / 排序 / 筛选（V2.10.0） ----------------

    def copy_cells(self, *args, cut=False):
        """按选中区域复制（矩形区域按区域，非矩形退回整行复制）。

        V4.2：单位工程工作区显示的是汇总表，Ctrl+C / 复制按钮复制整张汇总表。

        V3.4：表头拖动只改视觉顺序、不改逻辑列；这里按**表头视觉顺序**输出
        每行的 TSV，避免移动列后复制到 WPS 出现错列。
        V3.3：整行复制时同时写结构化剪贴板，粘贴到任意位置会**插入行**并把
        原有数据顺延，不覆盖已有数据；普通框选仍写 TSV，兼容 WPS / Excel。
        """
        if self._unit_summary_active():
            self.unit_summary.copy_to_clipboard()
            return
        idxs = self.table.selectedIndexes()
        if not idxs:
            return
        rect = self.table.sel_rect()
        sec = self.current_section
        cols = self._cols()
        if rect is None:
            self.copy_rows()
            return
        r0, r1, _, _ = rect
        # 关键：按当前表头视觉顺序输出列，而不是逻辑列循环
        vis_order = self.visual_col_order()
        vis_set = set(vis_order)
        sel_cols = self.sort_cols_visual(i.column() for i in idxs if i.column() in vis_set)
        lines = []
        for r in range(r0, r1 + 1):
            if r < len(sec.rows):
                row = sec.rows[r]
                vals = [self.cell_text_for(row, cols[c]['key'])
                        for c in sel_cols]
            else:
                vals = [''] * len(sel_cols)
            lines.append('\t'.join(vals))
        md = QMimeData()
        md.setText('\n'.join(lines))
        full_row = (len(sel_cols) == len(cols))
        if full_row:
            payload = {
                'kind': 'calcbook-rows', 'cut': bool(cut), 'full_row': True,
                'rows': [json.loads(json.dumps(sec.rows[r].to_dict()))
                         for r in range(r0, min(r1 + 1, len(sec.rows)))],
            }
            try:
                md.setData(CB_ROWS_MIME, QByteArray(
                    json.dumps(payload, ensure_ascii=False).encode('utf-8')))
            except Exception:
                pass
        QApplication.clipboard().setMimeData(md)
        self.status.showMessage(
            ('已剪切' if cut else '已复制') + ' %d 行 × %d 列%s'
            % (r1 - r0 + 1, len(sel_cols),
               '（粘贴时插入行，不覆盖已有数据）' if full_row else ''), 2500)

    # ---- 拖动填充 ----

    def apply_fill_drag(self, src, tgt):
        """填充柄松开：把源区值按 WPS 规则填充到目标区（自动序号）。"""
        sec = self.current_section
        cols = self._cols()
        r0, r1, c0, c1 = src
        tr0, tr1, tc0, tc1 = tgt
        vertical = (tc0, tc1) == (c0, c1)       # 纵向填充
        self.push_undo('拖动填充')
        added = 0
        if vertical and tr1 >= len(sec.rows):
            # 拖过最后一行：先把模型行补齐，再按自动序号填进去（V4.1）。
            cap = min(MAX_FILL_NEW_ROWS, MAX_ROWS - len(sec.rows))
            want = min(tr1, r1 + cap)           # 目标末行受一次填充上限约束
            need = max(0, want + 1 - len(sec.rows))
            unit = self._auto_unit_for(sec)
            for _ in range(need):
                row = Row()
                if unit:
                    row.unit = unit
                sec.rows.append(row)
            tr1 = want
            added = need
        n = 0
        if vertical:
            offsets = list(range(tr0 - r0, tr1 - r0 + 1))
            for c in range(c0, c1 + 1):
                key = cols[c]['key'] if c < len(cols) else ''
                if not key or key == 'value' or r0 >= len(sec.rows):
                    continue
                svals = [self.cell_text_for(sec.rows[r], key)
                         for r in range(r0, min(r1 + 1, len(sec.rows)))]
                if key == 'formula':
                    # 公式列只整体复制——尾号递增会悄悄改掉公式里的常数
                    newvals = [svals[i % max(1, len(svals))] for i in offsets]
                else:
                    newvals = fill_series(svals, offsets)
                for i, t in enumerate(range(tr0, tr1 + 1)):
                    if t >= len(sec.rows):
                        break
                    self._fill_write(sec.rows[t], key, newvals[i],
                                     sec.rows[r0 + (i % max(1, len(svals)))])
                    n += 1
        else:
            offsets = list(range(tc0 - c0, tc1 - c0 + 1))
            for r in range(r0, r1 + 1):
                if r >= len(sec.rows):
                    break
                row = sec.rows[r]
                svals = [self.cell_text_for(row, cols[c]['key'])
                         for c in range(c0, min(c1 + 1, len(cols)))]
                newvals = fill_series(svals, offsets)   # 横向一般不涉及公式列
                for i, t in enumerate(range(tc0, tc1 + 1)):
                    if t >= len(cols):
                        break
                    self._fill_write(row, cols[t]['key'], newvals[i], row)
                    n += 1
        self.project.recalc()
        self.refresh_table()
        self._dirty = True
        msg = '已填充 %d 个单元格' % n
        if added:
            msg += '，末尾自动增加 %d 行' % added
        self.status.showMessage(msg + '（Ctrl+Z 可撤销）', 4000)

    def _fill_write(self, row, key, val, src_row):
        """把填充值写进单元格（no_count 用布尔，其它用文本）。"""
        if key == 'no_count':
            row.no_count = bool(getattr(src_row, 'no_count', False))
            return
        if hasattr(row, key):
            setattr(row, key, str(val))
        else:
            row.custom[key] = str(val)

    # ---- 格式刷 ----

    def start_format_painter(self):
        """拾取当前单元格格式（字体 + 填充色），等待点击目标区域。"""
        r, c = self.table.currentRow(), self.table.currentColumn()
        sec = self.current_section
        cols = self._cols()
        if not (0 <= r < len(sec.rows)) or not (0 <= c < len(cols)):
            QMessageBox.information(self, APP_NAME, '请先选中要复制格式的单元格。')
            return
        key = cols[c]['key']
        row = sec.rows[r]
        font = dict((row.cell_font or {}).get(key) or {})
        fill = self.row_fill_for(row, cols[c])
        align = str((getattr(row, 'cell_align', None) or {}).get(key) or '')
        self._paint_fmt = {'font': font, 'fill': fill, 'align': align}
        self.table.paint_mode = True
        self.table.setCursor(Qt.CrossCursor)
        tip = []
        if font:
            tip.append('字体')
        if fill:
            tip.append('底色')
        if align:
            tip.append('对齐')
        self.status.showMessage('格式刷已拾取（%s）：点击或拖选目标单元格，'
                                'Esc 取消' % ('+'.join(tip) or '默认格式'), 6000)

    def cancel_painter(self):
        """Esc：取消格式刷 / 清除填充预览。"""
        if getattr(self.table, '_fill_drag', None) is not None:
            orig = getattr(self.table, '_fill_orig_rows', None)
            self.table._fill_drag = None
            self.table._fill_orig_rows = None
            if orig is not None:
                self.table.setRowCount(orig)
        if self._paint_fmt is not None:
            self._paint_fmt = None
            self.table.paint_mode = False
            self.table.setCursor(Qt.ArrowCursor)
            self.status.showMessage('已取消格式刷', 2000)

    def painter_apply(self, rect):
        """把拾取的格式刷到目标区域。"""
        fmt = self._paint_fmt
        self.table.paint_mode = False
        self.table.setCursor(Qt.ArrowCursor)
        self._paint_fmt = None
        if not fmt:
            return
        sec = self.current_section
        cols = self._cols()
        r0, r1, c0, c1 = rect
        self.push_undo('格式刷')
        n = 0
        for r in range(r0, r1 + 1):
            if r >= len(sec.rows):
                break
            row = sec.rows[r]
            for c in range(c0, c1 + 1):
                if c >= len(cols):
                    break
                key = cols[c]['key']
                if key in ('value', 'no_count'):
                    continue
                if fmt['font']:
                    row.cell_font[key] = dict(fmt['font'])
                else:
                    (row.cell_font or {}).pop(key, None)
                if fmt['fill']:
                    row.cell_fill[key] = fmt['fill']
                else:
                    (row.cell_fill or {}).pop(key, None)
                if getattr(row, 'cell_align', None) is None:
                    row.cell_align = {}
                if fmt.get('align'):
                    row.cell_align[key] = fmt['align']
                else:
                    (row.cell_align or {}).pop(key, None)
                n += 1
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('格式刷已应用 %d 个单元格（Ctrl+Z 可撤销）' % n, 4000)

    # ---- 排序 ----

    def sort_dialog(self):
        from ui_sortfilter import SortDialog, sort_rows_with_colors
        cols = self._cols()
        sec = self.current_section
        col = self.table.currentColumn()
        if not (0 <= col < len(cols)):
            col = 0
        res = SortDialog.exec(self, [c['title'] for c in cols], col)
        if not res:
            return
        cd = cols[res['col']]
        key = cd['key']
        items = [(self.cell_text_for(row, key), self.row_fill_for(row, cd))
                 for row in sec.rows]
        order = sort_rows_with_colors(items, res['mode'], res['pattern'],
                                      res['reverse'], res.get('regex_num', True))
        if order == list(range(len(sec.rows))):
            self.status.showMessage('顺序未变化', 2000)
            return
        self.push_undo('排序')
        sec.rows = [sec.rows[i] for i in order]
        self.project.recalc()
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('已按「%s」%s排序（%s，Ctrl+Z 可撤销）'
                                % (cd['title'], res['mode'],
                                   '降序' if res['reverse'] else '升序'), 4000)

    # ---- 筛选 ----

    def filter_dialog(self):
        from ui_sortfilter import FilterDialog, filter_match
        cols = self._cols()
        sec = self.current_section
        col = self.table.currentColumn()
        if not (0 <= col < len(cols)):
            col = 0
        # 收集当前分部所有列出现的填充色（对话框里可切换筛选列，颜色选项要齐）
        seen = []
        for cdef in cols:
            for row in sec.rows:
                colr = self.row_fill_for(row, cdef)
                if colr and colr not in seen:
                    seen.append(colr)
        colors = [('', '无填充')] + [(cv, cv) for cv in sorted(seen)]
        res = FilterDialog.exec(self, [c['title'] for c in cols], col, colors)
        if not res:
            return
        if res.get('clear'):
            self.clear_filter()
            return
        # V3.5.0：筛选灵敏度——空内容/坏正则会"点了像没反应"，这里直接拦截并说明
        if res['mode'] != '按填充颜色是' and not str(res.get('value', '')).strip():
            QMessageBox.information(self, APP_NAME,
                                    '筛选内容为空，没有可筛选的条件。\n'
                                    '请输入内容后再确定；要取消筛选请点「清除筛选」。')
            return
        if res['mode'] == '正则匹配':
            import re
            try:
                re.compile(str(res.get('value', '')))
            except re.error as e:
                QMessageBox.information(self, APP_NAME, '正则表达式有误：%s' % e)
                return
        # V3.5.0 关键修复：必须用对话框里选中的列，不能用打开前的当前列，
        # 否则用户在下拉框换列后“筛选没反应/隐藏错行”。
        sel_col = res.get('col', col)
        if not (0 <= sel_col < len(cols)):
            sel_col = col
        cd = cols[sel_col]
        self._filter = {'key': cd['key'], 'mode': res['mode'],
                        'value': res['value'], 'color_value': res['color_value']}
        self._apply_filter()

    def _apply_filter(self):
        """按生效的筛选条件隐藏当前分部不符合的行（只隐藏，不删数据）。"""
        f = self._filter
        sec = self.current_section
        cols = self._cols()
        if f and not any(c['key'] == f['key'] for c in cols):
            self._filter = None                     # 列被删了，筛选失效
            f = None
        if not f:
            for i in range(self.table.rowCount()):
                self.table.setRowHidden(i, False)
            if getattr(self, 'frozen', None) is not None:
                self.frozen.sync_hidden()
            return
        from ui_sortfilter import filter_match
        cd = next(c for c in cols if c['key'] == f['key'])
        shown = 0
        for i, row in enumerate(sec.rows):
            ok = filter_match(self.cell_text_for(row, f['key']),
                              self.row_fill_for(row, cd),
                              f['mode'], f['value'], f.get('color_value'))
            self.table.setRowHidden(i, not ok)
            shown += 1 if ok else 0
        # 筛选生效时把末尾的空占位行也藏起来
        for i in range(len(sec.rows), self.table.rowCount()):
            self.table.setRowHidden(i, True)
        self.status.showMessage('筛选中：「%s」%s%s，显示 %d/%d 行（工具栏/右键/筛选窗口均可取消筛选）'
                                % (cd['title'], f['mode'],
                                   f['value'] or f.get('color_value') or '',
                                   shown, len(sec.rows)), 6000)
        if getattr(self, 'frozen', None) is not None:
            self.frozen.sync_hidden()

    def clear_filter(self):
        """取消筛选：无条件显示全部行（含冻结镜像），没有筛选时给出明确提示。"""
        had = self._filter is not None
        self._filter = None
        self._apply_filter()
        self.status.showMessage('已清除筛选，显示全部行' if had
                                else '当前没有筛选', 2500)

    def update_selection_stats(self, *args):
        """WPS 式选区统计：单选/多选工程量列时显示 求和 / 平均值 / 计数。

        只统计“工程量”列里实际有数值的单元格；选中整行时也会带上该列的格子。
        """
        lab = getattr(self, 'lbl_sel_stats', None)
        if lab is None:
            return
        nums = []
        try:
            rows = self.current_section.rows
            value_cols = {c for c in range(self.table.columnCount())
                          if self.col_key(c) == 'value'}
            for idx in self.table.selectionModel().selectedIndexes():
                if not idx.isValid() or idx.column() not in value_cols:
                    continue
                if idx.row() >= len(rows):
                    continue
                v = rows[idx.row()].value
                if v is None or v == '':
                    continue
                try:
                    nums.append(float(v))
                except (TypeError, ValueError):
                    continue
        except Exception:
            nums = []
        if not nums:
            lab.setText('')
            return
        total = sum(nums)

        def _stat_fmt(v):
            s = fmt_num(v, 3)
            return s.rstrip('0').rstrip('.') if '.' in s else s

        lab.setText('求和=%s   平均值=%s   计数=%d'
                    % (_stat_fmt(total), _stat_fmt(total / len(nums)), len(nums)))

    def show_symbol_picker(self, btn=None):
        """弹出特殊符号面板（工程符号 + 钢筋等级 + 直径/半径），点选即插入。"""
        if btn is None:
            s = self.sender()
            btn = s if isinstance(s, QWidget) else None
        dlg = SymbolPicker(self.insert_symbol, self)
        dlg.adjustSize()
        self._place_popup(dlg, btn)
        dlg.show()
        self._symbol_picker = dlg   # 保持引用，防止被回收

    def focus_symbols(self):
        """旧的“定位符号栏”入口，保留为打开符号面板。"""
        self.show_symbol_picker()

    def toggle_tree_expand(self):
        """展开/折叠全部计算书与分部。"""
        # 依据当前是否已全部展开来决定动作
        any_collapsed = False
        def walk(item):
            nonlocal any_collapsed
            if item.childCount() and not item.isExpanded():
                any_collapsed = True
            for i in range(item.childCount()):
                walk(item.child(i))
        for i in range(self.tree.topLevelItemCount()):
            walk(self.tree.topLevelItem(i))
        def apply(item, expand):
            item.setExpanded(bool(expand and item.childCount()))
            for i in range(item.childCount()):
                apply(item.child(i), expand)
        for i in range(self.tree.topLevelItemCount()):
            apply(self.tree.topLevelItem(i), any_collapsed)
        self.status.showMessage('已' + ('展开' if any_collapsed else '折叠') + '全部节点', 2000)

    def _set_hilite(self, which, on):
        """统一处理当前行 / 列高亮开关：状态、设置、按钮外观、重绘。"""
        on = bool(on)
        if which == 'row':
            self._hilite_row = on
            self._set_setting('hilite_row', on)
        else:
            self._hilite_col = on
            self._set_setting('hilite_col', on)
        btn = (getattr(self, '_hilite_buttons', {}) or {}).get(
            '选中行高亮' if which == 'row' else '选中列高亮')
        if btn is not None and btn.isChecked() != on:
            btn.blockSignals(True)
            btn.setChecked(on)
            btn.blockSignals(False)
        self.table.viewport().update()
        label = '当前行' if which == 'row' else '当前列'
        self.status.showMessage(('已开启' if on else '已关闭') + label + '高亮', 2000)

    def toggle_row_highlight(self, checked=None):
        """开关当前行高亮（淡色底纹，不改选择模式）。"""
        self._set_hilite('row', (not self._hilite_row) if checked is None else checked)

    def toggle_col_highlight(self, checked=None):
        """开关当前列高亮（淡色底纹，不改选择模式）。"""
        self._set_hilite('col', (not self._hilite_col) if checked is None else checked)

    def _apply_table_font(self, family=None, size=None, refit=True):
        """把表格字体应用到工作区（单元格委托、行高自适应都以 table.font() 为基准）。

        注意：主窗口 QSS 里 QTableWidget 的 font-size 需要同步重建，
        否则样式表会覆盖 setFont 的字号（V2.8.2 踩坑）。
        """
        if family is None:
            family = getattr(self, '_font_family', '')
            size = getattr(self, '_font_size', 0)
        try:
            size = int(size)
        except Exception:
            size = 0
        table = getattr(self, 'table', None)
        if table is None:
            return
        if not family:
            # 没设过字体：恢复软件默认（微软雅黑 10pt）
            family = '微软雅黑'
            size = 10
        size = max(6, min(24, size))
        table.setFont(QFont(family, size))
        # 主窗口样式表里 QTableWidget 的 font-size 跟着改
        try:
            self.setStyleSheet(self._main_qss(size))
        except Exception:
            log_exception('表格字体样式表更新')
        if refit:
            try:
                if getattr(self, '_col_autofit', False):
                    self._auto_size_columns()
                if getattr(self, '_row_autofit', False):
                    self._apply_row_height_mode()
                table.viewport().update()
            except Exception:
                log_exception('表格字体应用后重排')

    def font_setup(self):
        """设置表格字体：字体类型来自系统字库（宋体/黑体/仿宋等），大小 6-24。"""
        from PyQt5.QtGui import QFontDatabase
        cur = self.table.font()
        dlg = QDialog(self)
        dlg.setWindowTitle('表格字体')
        v = QVBoxLayout(dlg)
        form = QFormLayout()
        fam = QComboBox()
        families = QFontDatabase().families()
        fam.addItems(families)
        fam.setEditable(True)
        fam.setInsertPolicy(QComboBox.NoInsert)
        if cur.family() in families:
            fam.setCurrentText(cur.family())
        else:
            fam.setEditText(cur.family())
        size = QSpinBox()
        size.setRange(6, 24)
        size.setValue(max(6, cur.pointSize() if cur.pointSize() > 0 else 10))
        form.addRow('字体：', fam)
        form.addRow('大小：', size)
        v.addLayout(form)
        tip = QLabel('更改应用到工作区表格，行高 / 列宽会按新字体自动重排')
        tip.setStyleSheet('color:#889; font-size:8.5pt;')
        v.addWidget(tip)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        v.addWidget(bb)
        if dlg.exec_() != QDialog.Accepted:
            return
        family = fam.currentText().strip()
        pt = int(size.value())
        if not family:
            return
        self._font_family = family
        self._font_size = pt
        self._set_setting('table_font_family', family)
        self._set_setting('table_font_size', pt)
        # V3.7.0：与「选项配置 → 显示配置 → 字体大小」保持一致
        self.options['font_size'] = pt
        self._save_json('options_json', self.options)
        self._apply_table_font(family, pt)
        self.status.showMessage('表格字体已设为 %s %d 号' % (family, pt), 3000)

    def precision_setup(self):
        """自由定制小数精度（工程量显示位数）。"""
        val, ok = QInputDialog.getInt(self, '定制精度', '工程量小数位数（0-6）：',
                                      self.precision, 0, 6, 1)
        if ok:
            self.precision = val
            self._set_setting('precision', val)
            self.refresh_table()
            self.status.showMessage('工程量精度已设为 %d 位小数' % val, 3000)

    def insert_note_tag(self):
        """在当前行备注追加标签（注释标注）。"""
        row = self.table.currentRow()
        if row < 0 or row >= len(self.current_section.rows):
            QMessageBox.information(self, APP_NAME, '请先选中一行。')
            return
        text, ok = QInputDialog.getText(self, '注释标签', '标注内容：', QLineEdit.Normal, '')
        if ok and text.strip():
            self.push_undo('注释标签')
            r = self.current_section.rows[row]
            tag = '[%s]' % text.strip()
            r.remark = (r.remark + ' ' if r.remark else '') + tag
            self.refresh_table()
            self._dirty = True

    def column_setup(self):
        """数据列定义：管理【当前计算书 / 明细表】的列（V3.9.3 起）。

        项目级默认列在本对话框里可改名（只作用于本表）与调宽；
        新增 / 删除只作用于本表的附加列，不影响其它表。
        """
        from PyQt5.QtWidgets import QListWidget, QListWidgetItem
        dlg = QDialog(self)
        dlg.setWindowTitle('数据列定义（当前表）')
        dlg.resize(520, 460)
        lay = QVBoxLayout(dlg)
        lay.addWidget(QLabel('仅作用于当前表「%s」：双击列名可重命名；可调整宽度；'
                             '新增 / 删除只影响本表。' %
                             getattr(getattr(self, 'current_section', None), 'name', '')))
        lst = QListWidget()
        for cd in self._cols():
            it = QListWidgetItem(f"{self._col_display_title(cd)}    宽度：{cd.get('width',100)}")
            it.setData(Qt.UserRole, cd['key'])
            it.setFlags(it.flags() | Qt.ItemIsEditable)
            lst.addItem(it)
        lay.addWidget(lst, 1)
        bar = QHBoxLayout()
        btn_editw = QPushButton('设置宽度')
        btn_add = QPushButton('新增列')
        btn_del = QPushButton('删除列')
        bar.addWidget(btn_editw); bar.addWidget(btn_add); bar.addWidget(btn_del)
        bar.addStretch(1)
        lay.addLayout(bar)

        def cur_cd():
            it = lst.currentItem()
            if not it:
                return None, it
            key = it.data(Qt.UserRole)
            for cd in self._cols():
                if cd['key'] == key:
                    return cd, it
            return None, it

        def rename(it):
            cd, _ = cur_cd()
            if cd and it.text().strip():
                new_title = it.text().split('    宽度')[0].strip()
                # V3.9.3：改名只作用于本表——附加列直接改自己的定义；
                # 项目级列用分部级列名覆盖，不动全局（其它表不受影响）
                if cd in (getattr(self.current_section, 'extra_columns', None) or []):
                    cd['title'] = new_title
                else:
                    if not isinstance(getattr(self.current_section, 'col_titles', None), dict):
                        self.current_section.col_titles = {}
                    self.current_section.col_titles[cd['key']] = new_title
                it.setText(f"{self._col_display_title(cd)}    宽度：{cd.get('width',100)}")
                self.refresh_table()
                self._dirty = True
        lst.itemChanged.connect(rename)

        def set_width():
            cd, it = cur_cd()
            if not cd:
                return
            w, ok = QInputDialog.getInt(self, '列宽', f"「{cd['title']}」宽度（像素）：",
                                        cd.get('width', 100), 40, 1000, 10)
            if ok:
                cd['width'] = w
                it.setText(f"{cd['title']}    宽度：{w}")
                self.refresh_table()
                self._dirty = True
        btn_editw.clicked.connect(set_width)

        def add_col():
            name, ok = QInputDialog.getText(self, '新增列', '列名称：', QLineEdit.Normal, '新列')
            if ok and name.strip():
                made = self._add_local_columns(1, name.strip())
                for cd in (made or []):
                    it = QListWidgetItem(f"{cd['title']}    宽度：{cd.get('width',120)}")
                    it.setData(Qt.UserRole, cd['key'])
                    it.setFlags(it.flags() | Qt.ItemIsEditable)
                    lst.addItem(it)
                self.project.recalc()
                self.refresh_table()
                self._dirty = True
        btn_add.clicked.connect(add_col)

        def del_col():
            cd, it = cur_cd()
            if not cd:
                return
            if cd not in (getattr(self.current_section, 'extra_columns', None) or []):
                QMessageBox.information(self, APP_NAME,
                                        '「%s」是项目级默认列，不能在单张表里删除；'
                                        '只能删除本表自己新增的列。' % cd['title'])
                return
            if QMessageBox.question(self, '确认', f"删除本表列「{cd['title']}」？该列在本表的数据也会删除。",
                                    QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
                return
            key = cd['key']
            sec = self.current_section
            old_letters = column_letters(self._cols())
            for row in sec.rows:   # 只清本表数据，其它表不受影响
                row.custom.pop(key, None)
            sec.extra_columns.remove(cd)
            # V5.1：列序与公式地址跟着改
            order = list(getattr(sec, 'col_order', None) or [])
            if key in order:
                order.remove(key)
                sec.col_order = order
            self.project.remap_section_letters(sec, old_letters, removed=(key,))
            lst.takeItem(lst.row(it))
            self.project.recalc()
            self.refresh_table()
            self._sync_visual_order()
            self._dirty = True
        btn_del.clicked.connect(del_col)

        bb = QDialogButtonBox(QDialogButtonBox.Close)
        bb.rejected.connect(dlg.reject)
        bb.accepted.connect(dlg.accept)
        lay.addWidget(bb)
        dlg.exec_()

    # ---------------- 工程 ----------------
    def new_project(self):
        if not self.confirm_discard():
            return
        # 新建时一并填写工程（项目）信息：名称、建设单位、施工单位、设计单位、日期、备注
        proj = Project('未命名工程')
        dlg = ProjectInfoDialog(proj, self, for_new=True)
        if dlg.exec_() != QDialog.Accepted:
            return
        dlg.apply()
        proj.name = proj.info.get('proj_name', '').strip() or '未命名工程'
        self.project = proj
        self.current_file = None
        self.current_section = self.project.root
        self._apply_default_rows(self.project.root)   # V3.7.4：新建工程预置空行
        self._undo_stack.clear()
        self._redo_stack.clear()
        self._pending_undo = None
        self.remember_file('')
        self.update_title()
        self.refresh_tree()
        self.refresh_table()
        self.status.showMessage('已新建工程：' + self.project.name, 4000)

    def confirm_discard(self):
        return QMessageBox.question(self, APP_NAME, '当前工程未保存的修改将丢失，继续？',
                                    QMessageBox.Yes | QMessageBox.No) == QMessageBox.Yes

    def save_project(self):
        if not self.current_file:
            return self.save_as()
        try:
            self.project.save(self.current_file)
            self._dirty = False
            self.remember_file(self.current_file)
            self.update_title()
            self.reset_autosave_timer()
            self.status.showMessage('已保存：' + os.path.basename(self.current_file), 3000)
        except Exception as e:
            QMessageBox.critical(self, '保存失败', str(e))

    def save_as(self):
        path, _ = QFileDialog.getSaveFileName(self, '另存工程',
                                              self.project.name + FILE_EXT,
                                              '工程量计算书工程 (%s)' % FILE_EXT + ';;所有文件 (*)')
        if path:
            if not path.lower().endswith(FILE_EXT):
                path += FILE_EXT
            self.current_file = path
            # 工程名还是“未命名工程”时，用文件名当工程名，标题栏不再显示“未命名工程”
            base = self.name_from_path(path)
            if (self.project.name or '').strip() in ('', '未命名工程'):
                self.project.name = base
                self.project.info['proj_name'] = base
                self.refresh_tree()
            self.save_project()
            self.add_recent(path)
            self.update_title()

    def add_recent(self, path):
        if path in self.recent:
            self.recent.remove(path)
        self.recent.insert(0, path)
        self.recent = self.recent[:10]
        self._set_setting('recent', self.recent)

    def update_recent_menu(self):
        pass

    def edit_info(self):
        dlg = ProjectInfoDialog(self.project, self)
        if dlg.exec_() == QDialog.Accepted:
            dlg.apply()
            self.update_title()
            self.refresh_tree()
            self.status.showMessage('工程信息已更新', 3000)

    def edit_constants(self):
        """批量编辑 / 粘贴常量（每行一个 @名称=数值）。"""
        text = '\n'.join(f'{k}={fmt_const(v)}' for k, v in self.project.constants.items())
        hint = ('每行一个：@名称=数值（常量全部自己定义）\n'
                '例如：@层高=3.6、@墙厚=0.24、@Φ8=0.395\n'
                '用法：公式里写 @层高×4、@Φ8×12\n'
                '需要钢筋单重可从“⋯”菜单一键插入模板')
        new, ok = QInputDialog.getMultiLineText(self, '批量编辑常量', hint, text)
        if ok:
            consts = {}
            notes = dict(getattr(self.project, 'constant_notes', None) or {})
            bad = []
            for line in new.splitlines():
                if '=' in line:
                    k, v = line.split('=', 1)
                    k, v = k.strip(), v.strip()
                    if not k:
                        continue
                    if not k.startswith('@'):
                        k = '@' + k
                    try:
                        consts[k] = float(v)
                    except ValueError:
                        bad.append(v)
            if bad:
                QMessageBox.warning(self, '常量错误',
                                    '以下数值不是数字，已跳过：\n' + '、'.join(bad[:8]))
            self.push_undo('批量改常量')
            self.project.constants = consts
            self.project.constant_notes = {k: v for k, v in notes.items() if k in consts}
            self.project.recalc()
            self.refresh_table()
            self.update_constants_display()
            self._dirty = True

    def recalc_all(self):
        self.project.recalc()
        self.refresh_table()
        self.status.showMessage('已重算全部公式', 3000)

    # ---------------- 报表 ----------------
    def export_excel(self):
        if self._unit_summary_active():      # V4.2：单位工程工作区导出的是汇总表
            self.unit_summary.export_excel()
            return
        self.project.recalc()
        path, _ = QFileDialog.getSaveFileName(self, '导出 Excel', self.project.name + '-工程量计算书.xlsx',
                                              'Excel 文件 (*.xlsx);;所有文件 (*)')
        if not path:
            return
        if not path.lower().endswith('.xlsx'):
            path += '.xlsx'
        try:
            export_xlsx(self.project, path, self.precision, self.project.report)
            QMessageBox.information(self, '导出成功', f'已导出：\n{path}\n\n可直接用 WPS 表格或 Excel 打开。')
        except Exception as e:
            QMessageBox.critical(self, '导出失败', str(e))

    def export_wps(self):
        """导出 WPS 表格（.xlsx，WPS 表格原生支持，可再另存为 .et）。"""
        if self._unit_summary_active():
            self.unit_summary.export_excel()
            return
        self.project.recalc()
        path, _ = QFileDialog.getSaveFileName(
            self, '导出 WPS 表格', self.project.name + '-工程量计算书.xlsx',
            'WPS 表格 (*.xlsx *.et);;所有文件 (*)')
        if not path:
            return
        low = path.lower()
        if low.endswith('.et'):
            path = path[:-3] + '.xlsx'      # .et 为 WPS 私有格式，改用 xlsx 生成
        elif not low.endswith('.xlsx'):
            path += '.xlsx'
        try:
            export_xlsx(self.project, path, self.precision, self.project.report)
        except Exception as e:
            QMessageBox.critical(self, '导出失败', str(e))
            return
        self.status.showMessage('已导出 WPS 表格：' + os.path.basename(path), 4000)
        if QMessageBox.question(self, '导出成功',
                                f'已生成：\n{path}\n\n是否立即用 WPS 表格打开？',
                                QMessageBox.Yes | QMessageBox.No,
                                QMessageBox.Yes) == QMessageBox.Yes:
            try:
                os.startfile(path)          # 交给系统默认程序（通常是 WPS 表格）
            except Exception as e:
                QMessageBox.warning(self, '打开失败',
                                    f'请手动打开该文件：\n{path}\n\n{e}')

    def page_setup(self):
        """页面设置：页边距（上下左右）、页眉页脚、纸张方向、对齐方式。"""
        dlg = ReportSettingsDialog(self.project.report, self)
        if dlg.exec_() == QDialog.Accepted:
            dlg.apply()
            self.project.report = dlg.report
            self.print_preview()
            self.status.showMessage('页面设置已保存（打印预览与导出时生效）', 3000)

    def report_settings(self):
        self.page_setup()

    def _report_style(self):
        """报表的单元格对齐方式。"""
        rep = self.project.report or {}
        va = {'center': 'middle', 'top': 'top', 'bottom': 'bottom'}.get(rep.get('valign', 'center'), 'middle')
        ha = rep.get('halign', 'left')
        return va, ha

    def _active_columns(self):
        """当前打印区域涉及的列；未设置打印区域时返回全部列。"""
        area = getattr(self, '_print_area', None)
        if area and area.get('keys'):
            keys = set(area['keys'])
            return [c for c in self._cols() if c.get('key') in keys]
        return self._cols()

    def _report_col_pct(self):
        """各列宽度百分比：优先取界面上当前的真实列宽（含手动拖动后的宽度）。"""
        table = getattr(self, 'table', None)
        cols = self._active_columns()
        key_index = {c.get('key'): i for i, c in enumerate(self._cols())}
        cw = []
        for i, c in enumerate(cols):
            w = 0.0
            src = key_index.get(c.get('key'), i)
            if table is not None and src < table.columnCount():
                try:
                    w = float(table.columnWidth(src))
                except Exception:
                    w = 0.0
            if w <= 0:
                try:
                    w = float(c.get('width', 100) or 100)
                except Exception:
                    w = 100.0
            if c.get('key') == 'no_count':
                w = max(w, 72.0)
            cw.append(w)
        tot = sum(cw) or 1.0
        pct = [w / tot * 100.0 for w in cw]
        # 窄列（编号/单位/工程量/备注/不计）保证最小占比，避免表头与数字被挤成两行
        MINPCT = {'code': 12.0, 'unit': 6.5, 'value': 9.5, 'no_count': 6.0, 'remark': 10.0}
        for _ in range(2):
            pct = [max(pct[i], MINPCT.get(c['key'], 0.0))
                   for i, c in enumerate(cols)]
            _sum = sum(pct) or 1.0
            pct = [x / _sum * 100.0 for x in pct]
        return pct

    def _report_row_pad(self, row=None):
        """按界面当前行高生成单元格上下内边距（Qt 富文本只认 padding，不认 height）。"""
        h = self._row_height_default if hasattr(self, '_row_height_default') else 34
        if row is not None:
            h = getattr(self, '_row_height_cache', {}).get(id(row), h)
        try:
            h = float(h)
        except Exception:
            h = 34.0
        base = QFontMetrics(QFont('微软雅黑', 9)).height() + 6
        pad = 3 + max(0, int(h - base)) // 2
        return int(max(3, min(60, pad)))

    def _report_table_open(self, pct):
        """表格开始标签（含列宽比例）。"""
        va, ha = self._report_style()
        return ('<table border="1" cellspacing="0" cellpadding="3" width="100%" '
                f'style="font-size:9pt;vertical-align:{va};text-align:{ha}">'
                '<colgroup>' + ''.join('<col width="%.1f%%">' % x for x in pct)
                + '</colgroup>')

    def footer_fields(self):
        """页脚左 / 中 / 右文本；旧版单一 footer 字段作为中间文字兼容。"""
        rep = self.project.report or {}
        left = str(rep.get('footer_left', '') or '')
        center = str(rep.get('footer_center', '') or '')
        right = str(rep.get('footer_right', '') or '')
        if not (left or center or right):
            center = str(rep.get('footer', '') or '')
        return left, center, right

    def footer_font_spec(self):
        """页脚字体（字体名, 磅）。

        默认与计算书表格字号一致（表格是 9pt），页脚页码不再比正文大一号。
        """
        rep = self.project.report or {}
        fam = str(rep.get('footer_font') or '微软雅黑')
        try:
            pt = float(rep.get('footer_font_size') or 9.0)
        except (TypeError, ValueError):
            pt = 9.0
        pt = max(5.0, min(40.0, pt))
        return fam, pt

    def report_head_html(self):
        """报表「头部」：报表页眉 + 标题 + 表头行 —— 每一页都会重复打印。"""
        rep = self.project.report or {}
        cols = self._active_columns()
        headers = [c['title'] for c in cols]
        pct = self._report_col_pct()
        parts = []
        if rep.get('header'):
            parts.append(f'<div style="text-align:center;font-size:9pt;color:#888;'
                         f'border-bottom:1px solid #ccc;padding:3px">{rep["header"]}</div>')
        title = rep.get('title') or (self.project.name + ' 工程量计算书')
        parts.append(f'<h2 style="text-align:center;font-size:15pt">{title}</h2>')
        parts.append(self._report_table_open(pct))
        parts.append('<tr>' + ''.join(
            '<th width="%.1f%%" style="background:#D9E2F3">%s</th>' % (pct[i], h)
            for i, h in enumerate(headers)) + '</tr>')
        parts.append('</table>')
        return ''.join(parts)

    def report_body_rows(self, content_w=None, content_h=None):
        """报表正文各行（<tr>…</tr> 列表），供手动分页与整份 HTML 共用。

        content_w / content_h 传入时：把「高过一页」的行自动缩字号；
        配合 ReportRenderer 的逐行装箱分页，保证任何行都不会被页边界
        从中间切开 —— Qt 富文本对放不进当页剩余空间的表格行是直接
        切半续到下一页的（实测），所以必须自己按行分页。
        """
        from ui_printpreview import measure_table_h, footer_height_px
        va, ha = self._report_style()
        area = getattr(self, '_print_area', None)
        cols = self._active_columns()
        ncol = len(cols)
        pct = self._report_col_pct()
        # 每页正文可用高度（扣掉每页都有的表头与页脚）
        avail_h = 0.0
        if content_w and content_h:
            head_h = measure_table_h(self.report_head_html(), content_w)
            _fam, fpt = self.footer_font_spec()
            avail_h = max(60.0, float(content_h) - head_h - footer_height_px(fpt))
        self._print_shrunk = 0
        self._print_oversize = 0
        # 行高缓存：同一行 HTML 反复刷新预览时不必重复建文档测量
        cache = getattr(self, '_row_h_cache', None)
        if cache is None:
            cache = self._row_h_cache = {}

        def cell_texts(r):
            out = []
            for cd in cols:
                key = cd['key']
                if key == 'no_count':
                    text = '是' if r.no_count else ''
                else:
                    # V3.9：备注列 / 自定义列里写了公式 → 显示算出来的数值
                    text = cell_display_text(
                        r, key, precision_for_unit(r.unit, self.precision))
                out.append(text)
            return out

        def row_html(r, font_pt):
            """一行数据（font_pt 可调，用于超高行自动缩字号）。"""
            texts = cell_texts(r)
            tds = []
            for k, cd in enumerate(cols):
                key = cd['key']
                text = texts[k]
                # 填充色优先级：单元格 > 整行 > 整列
                bg = (getattr(r, 'cell_fill', None) or {}).get(key) or \
                    getattr(r, 'fill', '') or cd.get('fill', '') or ''
                pad = self._report_row_pad(r)
                style = ('font-size:%gpt;vertical-align:%s;padding-top:%dpx;'
                         'padding-bottom:%dpx;' % (font_pt, va, pad, pad)) + \
                        ('background:%s;' % bg if bg else '')
                tds.append('<td width="%.1f%%" style="%s">%s</td>'
                           % (pct[k] if k < len(pct) else 0, style, text))
            return '<tr>' + ''.join(tds) + '</tr>'

        def measure_row(html_row):
            """单独量一行的高度（放进同样列宽的表格里量，带缓存）。

            用 measure_table_h（documentSize 口径，含单元格内边距与
            边框）—— 与 ReportRenderer 手动分页用的是同一把尺子。
            """
            if not (content_w and avail_h):
                return 0.0
            got = cache.get(html_row)
            if got is not None:
                return got
            html = ('<table border="1" cellspacing="0" cellpadding="3" width="100%" '
                    'style="font-size:9pt;vertical-align:' + va + '">')
            html += '<colgroup>' + ''.join('<col width="%.1f%%">' % x for x in pct)
            html += '</colgroup>' + html_row + '</table>'
            h = measure_table_h(html, content_w)
            cache[html_row] = h
            return h

        rows = []

        def walk(sec, level=0):
            hdr = f'<tr><td colspan="{ncol}" style="background:#fff2cc"><b>{"　"*level}{sec.name}</b></td></tr>'
            rows.append(hdr)
            for ri, r in enumerate(sec.rows):
                if area and (sec is not area.get('section') or ri not in area.get('rows', ())):
                    continue
                html_row = row_html(r, 9.0)
                if avail_h:
                    h = measure_row(html_row)
                    if h > avail_h:
                        done = False
                        for pt in (8.0, 7.0, 6.5, 6.0, 5.5, 5.0):
                            trial = row_html(r, pt)
                            if measure_row(trial) <= avail_h:
                                html_row = trial
                                self._print_shrunk += 1
                                done = True
                                break
                        if not done:
                            # 缩到最小仍超页：单独占页并交给渲染器按页拆开，至少内容都在
                            html_row = row_html(r, 5.0)
                            self._print_oversize += 1
                rows.append(html_row)
            if area and sec is area.get('section'):
                vals = [r.value for ri, r in enumerate(sec.rows)
                        if ri in area.get('rows', ()) and not getattr(r, 'no_count', False)
                        and r.value is not None]
                t = sum(float(v) for v in vals) if vals else None
            else:
                t = sec.total() if not area else None
            if t is not None:
                # 小计值放在"工程量"列，其余列留空
                vidx = ncol - 1
                for _i, _c in enumerate(cols):
                    if _c['key'] == 'value':
                        vidx = _i
                        break
                tail = ''.join('<td></td>' for _ in range(ncol - vidx - 1))
                rows.append(
                    '<tr style="background:#e2efda">'
                    f'<td colspan="{max(1, vidx)}" align="right"><b>小计</b></td>'
                    f'<td width="{pct[vidx]:.1f}%"><b>{fmt_num(t, section_precision(sec, self.precision))}</b></td>'
                    + tail + '</tr>')
            for c in sec.children:
                walk(c, level + 1)
        for book in (self.project.books or [self.project.root]):
            walk(book, 0)
        return rows

    def report_table_open_html(self):
        """正文表格的 <table> 开头（列宽已按当前列定义分配），供手动分页拼页使用。"""
        return self._report_table_open(self._report_col_pct())

    def report_body_html(self, content_w=None, content_h=None):
        """报表「正文」：数据表格（不含表头行），整份一个字符串。

        仅用于不关心分页的场合（HTML 导出等）；预览 / 打印走
        report_body_rows + ReportRenderer 手动分页，整行不跨页。
        """
        parts = [self.report_table_open_html()]
        parts += self.report_body_rows(content_w, content_h)
        parts.append('</table>')
        # 页脚统一由 ReportRenderer 在每页底部绘制（左/中/右 + 自动页码），这里不再插入
        return ''.join(parts)

    def _report_page_px(self):
        """按当前纸张 / 方向 / 页边距算可打印区尺寸（文档像素）。"""
        from ui_printpreview import px_per_cm, paper_mm
        rep = self.project.report or {}
        w_mm, h_mm = paper_mm(rep)
        w_cm, h_cm = w_mm / 10.0, h_mm / 10.0
        if rep.get('orientation') == 'landscape':
            w_cm, h_cm = h_cm, w_cm
        margins = rep.get('margins') or {}
        m0 = float(rep.get('margin', 1.9))
        mt = float(margins.get('top', m0)); mb = float(margins.get('bottom', m0))
        ml = float(margins.get('left', m0)); mr = float(margins.get('right', m0))
        cw = max(40.0, (w_cm - ml - mr) * px_per_cm())
        ch = max(40.0, (h_cm - mt - mb) * px_per_cm())
        return cw, ch

    def report_html(self, with_margins=True):
        """生成报表 HTML（整份 = 头部 + 正文）。with_margins=False 用于真实打印
        （页边距交给打印机）；打印时按页拆分，见 report_head_html / report_body_html。"""
        rep = self.project.report or {}
        margins = rep.get('margins') or {}
        m0 = float(rep.get('margin', 1.9))
        mt = float(margins.get('top', m0))
        mb = float(margins.get('bottom', m0))
        ml = float(margins.get('left', m0))
        mr = float(margins.get('right', m0))
        cw, ch = self._report_page_px()
        inner = self.report_head_html() + self.report_body_html(cw, ch)
        if with_margins:
            return f'<div style="padding:{mt}cm {mr}cm {mb}cm {ml}cm;">{inner}</div>'
        return inner

    def selected_print_area(self):
        """把表格当前选中区域转成打印区域（行索引 + 列 key + 所属分部）。"""
        sel = self.table.selectionModel()
        indexes = sel.selectedIndexes() if sel is not None else []
        if not indexes:
            r, c = self.table.currentRow(), self.table.currentColumn()
            if r < 0 or c < 0:
                return None
            indexes = [self.table.model().index(r, c)]
        rows = sorted({i.row() for i in indexes if i.row() >= 0})
        keys = []
        for c in sorted({i.column() for i in indexes if i.column() >= 0}):
            key = self.col_key(c)
            if key and key not in keys:
                keys.append(key)
        if not rows or not keys:
            return None
        return {'section': self.current_section, 'rows': set(rows), 'keys': keys}

    def set_print_area(self):
        """把当前选中单元格设为打印区域，并打开预览确认。"""
        area = self.selected_print_area()
        if area is None:
            QMessageBox.information(self, APP_NAME, '请先在表格里选中要打印的行 / 列区域。')
            return
        self._print_area = area
        self.print_preview()
        self.status.showMessage('已设置打印区域：%d 行 × %d 列（点“清除打印区域”可恢复全部）'
                                % (len(area['rows']), len(area['keys'])), 5000)

    def clear_print_area(self):
        """清除打印区域，恢复打印整张计算书。"""
        self._print_area = None
        if hasattr(self, 'preview_pane'):
            self.preview_pane.refresh()
        self.status.showMessage('已清除打印区域，将打印整张计算书', 3000)

    def print_preview(self):
        """切到报表页并刷新纸张预览（页边距可直接拖动调整）。"""
        if self._unit_summary_active():      # 单位工程工作区：预览汇总表
            self.unit_summary.print_preview()
            return
        self.preview_pane.refresh()
        self.tabs.setCurrentIndex(1)

    def make_printer(self):
        """按当前报表设置创建 QPrinter（纸张大小/方向/页边距已应用）。"""
        from PyQt5.QtPrintSupport import QPrinter
        from PyQt5.QtGui import QPageLayout, QPageSize
        rep = self.project.report or {}
        printer = QPrinter(QPrinter.HighResolution)
        printer.setDocName('%s 工程量计算书' % self.project.name)
        try:
            # 纸张：取页面设置里选定的尺寸（mm），交给打印机驱动匹配最接近的纸型
            paper = paper_of(rep)
            printer.setPageSize(QPageSize(QSizeF(paper['w'], paper['h']),
                                          QPageSize.Millimeter, paper['name']))
            landscape = rep.get('orientation') == 'landscape'
            printer.setPageOrientation(QPageLayout.Landscape if landscape else QPageLayout.Portrait)
            margins = rep.get('margins') or {}
            m0 = float(rep.get('margin', 1.9))
            # PyQt5 的 setPageMargins 是 (左, 上, 右, 下, 单位) 五参数版
            printer.setPageMargins(float(margins.get('left', m0)) * 10.0,
                                   float(margins.get('top', m0)) * 10.0,
                                   float(margins.get('right', m0)) * 10.0,
                                   float(margins.get('bottom', m0)) * 10.0,
                                   QPrinter.Millimeter)
        except Exception:
            pass    # 个别驱动不支持以上设置时用驱动默认值
        return printer

    def prefill_print_dialog(self, dlg):
        """把页面设置里的打印范围预填到系统打印窗口。

        系统打印框的「页码范围」默认是「全部页」，用户不知道这里也能选范围；
        预填之后打开就能看到当前范围，也能临时改成别的。
        """
        try:
            from PyQt5.QtPrintSupport import QPrintDialog
            af, at = self.app_print_range()
            if af > 0 or at > 0:
                dlg.setPrintRange(QPrintDialog.PageRange)
                dlg.setFromTo(max(1, af or 1), max(1, at or 1))
                return True
        except Exception:
            pass
        return False

    def print_report(self):
        """连系统打印机真实打印（Ctrl+P）：每一页都带表头。"""
        if self._unit_summary_active():      # 单位工程工作区：打印汇总表
            self.unit_summary.print_()
            return
        try:
            from PyQt5.QtPrintSupport import QPrintDialog
            from PyQt5.QtGui import QPainter
        except Exception as e:      # 缺少打印模块时给出提示
            QMessageBox.warning(self, APP_NAME, '当前环境缺少打印组件：%s' % e)
            return
        printer = self.make_printer()
        dlg = QPrintDialog(printer, self)
        dlg.setWindowTitle('打印工程量计算书')
        # 先算一次总页数，让系统打印对话框里的「页码范围」知道有几页
        try:
            est, _s = self.build_report_renderer(printer)
            dlg.setMinMax(1, max(1, est.page_count))
        except Exception:
            pass
        # 页面设置里指定了范围 → 预填到系统打印框（打开就能看到，也能临时改）
        self.prefill_print_dialog(dlg)
        if dlg.exec_() != QDialog.Accepted:
            return
        try:
            renderer, scale = self.build_report_renderer(printer)
            lo, hi = self.resolve_print_range(printer, renderer.page_count, dlg)
            pages = self.paint_report_to_printer(printer, renderer=renderer,
                                                 scale=scale, dlg=dlg)
        except Exception as e:
            QMessageBox.warning(self, APP_NAME, '打印失败：%s' % e)
            return
        if pages <= 0:
            self.status.showMessage('本次没有可打印的页面（页码范围为空，请检查'
                                    '系统打印窗口或页面设置里的页码范围）', 6000)
            return
        rng = '全部 %d 页' % renderer.page_count
        if (lo, hi) != (1, renderer.page_count):
            rng = '第 %d–%d 页（全文共 %d 页）' % (lo, hi, renderer.page_count)
        msg = '已发送到打印机：%s（本次打印 %s）' % (printer.printerName(), rng)
        if getattr(self, '_print_range_conflict', False):
            msg += '；系统打印框的范围与页面设置矛盾，已按系统打印框执行'
        shrunk = getattr(self, '_print_shrunk', 0)
        over = getattr(self, '_print_oversize', 0)
        if shrunk:
            msg += '；%d 行计算式过长已自动缩小字号以保证整行印全' % shrunk
        if over:
            msg += '；%d 行内容极长（即使缩小字号也超过一页）' % over
        self.status.showMessage(msg, 6000)

    def build_report_renderer(self, printer):
        """按打印机可打印区构建报表渲染器（手动分页，每页都带表头）。

        返回 (渲染器, 缩放系数)。缩放系数把「文档像素」换算成打印机像素：
        Qt 富文本按屏幕逻辑 DPI 排 px，纸张可打印区要按 打印机DPI/屏幕DPI
        折算，否则字号会被放大、表格列宽不够导致编号折行。
        """
        from ui_printpreview import ReportRenderer
        scale = max(1.0, printer.resolution() / max(72.0, float(screen_dpi())))
        rect = printer.pageRect()
        cw = rect.width() / scale
        ch = rect.height() / scale
        fl, fc, fr = self.footer_fields()
        ffam, fpt = self.footer_font_spec()
        # 正文逐行装箱手动分页：整行绝不跨页；超页的行先缩字号，仍超才续页
        body_rows = self.report_body_rows(cw, ch)
        renderer = ReportRenderer(self.report_head_html(), None, cw, ch,
                                  fl, fc, fr, show_page_no=True,
                                  body_rows=body_rows,
                                  table_open=self.report_table_open_html(),
                                  footer_font=ffam, footer_pt=fpt)
        return renderer, scale

    def app_print_range(self):
        """页面设置里记的打印范围 (from, to)；(0, 0) 表示不限。"""
        rep = self.project.report or {}
        try:
            f = int(rep.get('print_from') or 0)
            t = int(rep.get('print_to') or 0)
        except (TypeError, ValueError):
            f = t = 0
        return max(0, f), max(0, t)

    def dialog_print_range(self, printer, dlg=None):
        """系统打印窗口里用户选的页码范围 (from, to)；没选返回 (0, 0)。

        Qt 的 Windows 原生打印对话框接受后，会把用户填的范围回写到
        **QPrintDialog**（fromPage / toPage），**同时也写进 QPrinter**
        （QPrinter::fromPage / toPage）—— 见 Qt 5.15 源码
        qprintdialog_win.cpp 的 qt_win_read_back_PRINTDLGEX()。
        两处都读，谁有值算谁的；「当前页」= 只打第 1 页。
        """
        lo = hi = 0
        cur = False
        try:
            if dlg is not None:
                from PyQt5.QtPrintSupport import QAbstractPrintDialog
                if dlg.printRange() == QAbstractPrintDialog.CurrentPage:
                    cur = True
                lo, hi = int(dlg.fromPage()), int(dlg.toPage())
        except Exception:
            pass
        try:
            from PyQt5.QtPrintSupport import QPrinter
            if printer.printRange() == QPrinter.CurrentPage:
                cur = True
            plo, phi = int(printer.fromPage()), int(printer.toPage())
            if lo <= 0 and hi <= 0 and (plo > 0 or phi > 0):
                lo, hi = plo, phi
        except Exception:
            pass
        if cur:
            return 1, 1
        if lo <= 0 and hi <= 0:
            return 0, 0
        return lo, hi

    def resolve_print_range(self, printer, total_pages, dlg=None):
        """本次要打印的页码范围（1-based，闭区间）；hi < lo 表示本次不打印。

        规则（V3.8）：
        1. **系统打印窗口里选的「页码范围」优先** —— 那是用户当下的明确选择；
        2. 页面设置里的「打印页码范围」作为默认值（系统框选「全部页」时用它）；
        3. 两处都有时取交集；交集为空（互相矛盾）时以系统框为准并给出提示；
        4. 「当前页」= 只打第 1 页；
        5. 超出实际页数的部分夹到 [1, 总页数]。

        手动逐页绘制时打印引擎**不认**页码范围（实测：设 1-1 仍打印全部），
        所以必须自己过滤 —— 这就是「设置只打印一页却全打印了」的根因。
        """
        total = max(1, int(total_pages))
        sys_lo, sys_hi = self.dialog_print_range(printer, dlg)
        app_lo, app_hi = self.app_print_range()
        has_sys = (sys_lo > 0 or sys_hi > 0)
        has_app = (app_lo > 0 or app_hi > 0)
        conflict = False
        if has_sys:
            lo = max(1, sys_lo)
            hi = sys_hi if sys_hi > 0 else total
        else:
            lo, hi = 1, total
        if has_app:
            a_lo = app_lo if app_lo > 0 else 1
            a_hi = app_hi if app_hi > 0 else total
            if has_sys:
                n_lo, n_hi = max(lo, a_lo), min(hi, a_hi)
                if n_hi >= n_lo:
                    lo, hi = n_lo, n_hi
                else:
                    conflict = True       # 两处矛盾：以系统打印框为准
            else:
                lo, hi = a_lo, a_hi
        lo = max(1, min(lo, total))
        hi = min(hi, total)
        self._print_range_conflict = conflict
        if hi < lo:
            return lo, lo - 1        # 两处范围没有交集：本次不打印
        return lo, hi

    def paint_report_to_printer(self, printer, renderer=None, scale=None, dlg=None):
        """逐页绘制到打印机：每页先画表头，再画该页正文。

        Qt 富文本不支持跨页重复表头（<thead> 只在表格顶部出现），
        所以这里把表头单独做成一个文档，按页切片自己画 —— 打印与预览完全一致。

        Qt 富文本按“屏幕逻辑 DPI”排 px（本机 150% 缩放时为 144dpi），
        所以纸张可打印区要按 打印机DPI/屏幕DPI 折算成文档 px 宽度，
        否则字号会被放大 1.5 倍、表格列宽不够导致编号折行。

        只打印「页码范围」内的页（见 resolve_print_range）。
        """
        from PyQt5.QtGui import QPainter
        if renderer is None:
            renderer, scale = self.build_report_renderer(printer)
        if scale is None:
            scale = max(1.0, printer.resolution() / max(72.0, float(screen_dpi())))
        lo, hi = self.resolve_print_range(printer, renderer.page_count, dlg)
        if hi < lo:              # 页码范围为空：什么都不打
            self._print_range = (lo, hi, renderer.page_count)
            return 0
        # 页码范围由我们自己过滤（逐页绘制时打印引擎不认范围），
        # 所以先把打印机上的范围清掉 —— 否则导出 PDF 时引擎会再按范围
        # 过滤一次，出现「要 3 页只出来 1 页」的双重过滤。
        try:
            from PyQt5.QtPrintSupport import QPrinter
            printer.setPrintRange(QPrinter.AllPages)
            printer.setFromTo(0, 0)
        except Exception:
            pass
        painter = QPainter(printer)
        try:
            painter.scale(scale, scale)
            for i in range(lo - 1, hi):
                if i > lo - 1:
                    printer.newPage()
                renderer.draw_page(painter, i, 0.0, 0.0)
        finally:
            painter.end()
        self._print_range = (lo, hi, renderer.page_count)
        return max(0, hi - lo + 1)

    def estimate_doc_pages(self, doc, printer):
        """估算富文本文档按当前纸张分页后的页数。

        QTextDocument 本身没分页时 pageCount() 恒为 1；真正打印时 Qt 会克隆
        一份并按纸张分页，所以这里复制一份内容、按同样的纸张量一次页数
        （实测与真实打印的页数一致）。
        """
        try:
            from PyQt5.QtGui import QTextDocument
            from PyQt5.QtCore import QSizeF
            tmp = QTextDocument()
            tmp.setHtml(doc.toHtml())
            dpi = float(printer.logicalDpiX() or 96) or 96.0
            scale = dpi / 96.0
            tmp.setPageSize(QSizeF(printer.width() / scale, printer.height() / scale))
            return max(1, int(tmp.pageCount()))
        except Exception:
            return 1

    def print_document(self, printer, doc, title='打印', total=None):
        """打印一个 QTextDocument（报表预览用），页码范围同样可控。

        Qt 的 QTextDocument::print() 读的就是打印机上的 fromPage / toPage
        （见 qtextdocument.cpp：``int fromPage = pd->fromPage;``），
        所以把范围写回打印机即可生效 —— 原生打印机和导出 PDF 都一样，
        不用自己逐页画。
        """
        try:
            from PyQt5.QtPrintSupport import QPrintDialog, QPrinter
        except Exception as e:
            QMessageBox.warning(self, APP_NAME, '当前环境缺少打印组件：%s' % e)
            return 0
        dlg = QPrintDialog(printer, self)
        dlg.setWindowTitle(title)
        # 清掉打印机上残留的页码范围（预览渲染或上次打印可能留下值），
        # 否则会被误当成「用户选的范围」
        try:
            printer.setPrintRange(QPrinter.AllPages)
            printer.setFromTo(0, 0)
        except Exception:
            pass
        if not total or int(total) <= 0:
            total = self.estimate_doc_pages(doc, printer)
        total = max(1, int(total))
        try:
            dlg.setMinMax(1, total)
        except Exception:
            pass
        self.prefill_print_dialog(dlg)
        if dlg.exec_() != QDialog.Accepted:
            return 0
        lo, hi = self.resolve_print_range(printer, total, dlg)
        if hi < lo:
            self.status.showMessage('本次没有可打印的页面（页码范围为空）', 5000)
            return 0
        self.print_document_with_range(printer, doc, lo, hi)
        msg = '已发送到打印机：%s（本次打印第 %d–%d 页，全文共 %d 页）' % (
            printer.printerName(), lo, hi, total)
        self.status.showMessage(msg, 6000)
        return hi - lo + 1

    def print_document_with_range(self, printer, doc, lo, hi):
        """把 QTextDocument 按 [lo, hi] 页范围打印出去。

        Qt 的 QTextDocument::print() 读打印机上的 fromPage / toPage
        （qtextdocument.cpp：``int fromPage = pd->fromPage;``），
        所以只要把范围写回打印机就生效 —— 原生打印机、导出 PDF 都一样。
        """
        try:
            from PyQt5.QtPrintSupport import QPrinter
            printer.setPrintRange(QPrinter.PageRange)
            printer.setFromTo(int(lo), int(hi))
        except Exception:
            pass
        doc.print_(printer)

    def insert_symbol(self, ch):
        """把特殊字符插入到当前输入位置（内联编辑器 / 公式辅助框 / 单元格）。"""
        self._insert_formula_text(ch, 0)

    def insert_function(self, text, back=0):
        """插入函数模板（如 sqrt()），back=插入后光标回退字符数。"""
        self._insert_formula_text(text, back)

    def insert_quick_function(self, tmpl):
        """快捷行上的内置函数按钮：把函数模板插到光标处。

        没有正在编辑的格时，落到当前行的可写公式格（默认「计算公式」列；
        明细子目里每一格都能写公式）——总比点了没反应强。
        """
        ed = getattr(self, '_cell_editor', None)
        if ed is not None and ed.isVisible():
            self.insert_function(tmpl)
            return
        row = self.table.currentRow()
        if row < 0:
            row = 0
        target = -1
        cur = self.table.currentColumn()
        if cur >= 0 and self._col_is_formula_cell(self.col_key(cur)):
            target = cur
        else:
            for j, cd in enumerate(self._cols()):
                if self._col_is_formula_cell(str(cd.get('key', ''))):
                    target = j
                    break
        if target >= 0:
            self.table.setCurrentCell(row, target)
            app = QApplication.instance()
            if app is not None:
                app.processEvents()
        self.insert_function(tmpl)

    def _insert_formula_text(self, text, back=0):
        """按优先级插入文本：正在编辑的表格单元格 → 公式辅助框 → 当前单元格末尾。"""
        # 1) 表格里正在编辑的公式单元格
        ed = self._cell_editor
        if ed is not None and ed.isVisible():
            ed.insert(text)
            if back:
                ed.setCursorPosition(max(0, ed.cursorPosition() - back))
            ed.setFocus()
            return
        # 2) 公式辅助框（只读时尝试激活当前公式单元格）
        editor = self._ensure_formula_edit()
        if editor is not None:
            cur = editor.textCursor()
            cur.insertText(text)
            if back:
                cur.movePosition(QTextCursor.Left, QTextCursor.MoveAnchor, back)
            editor.setTextCursor(cur)
            editor.setFocus()
            return
        # 3) 当前单元格文本末尾
        row = self.table.currentRow()
        col = self.table.currentColumn()
        if row < 0 or col < 0:
            return
        item = self.table.item(row, col)
        k = self.col_key(col)
        # V5.1：明细子目的工程量格也能直接写公式
        if item is None or k == 'no_count' or (k == 'value'
                                               and not self._is_detail_section()):
            return
        item.setText((item.text() or '') + text)
        self.table.setCurrentCell(row, col)

    def _ensure_formula_edit(self):
        """返回可写的公式辅助框；只读时若当前是可写公式的单元格则激活它。"""
        if not self.formula_help.isReadOnly():
            return self.formula_help
        row = self.table.currentRow()
        col = self.table.currentColumn()
        if col < 0 or not self._col_is_formula_cell(self.col_key(col)):
            return None
        if row < 0 or row >= len(self.current_section.rows):
            return None
        self._formula_row = row
        self._formula_col = col
        self.formula_help.setReadOnly(False)
        self.formula_help.setStyleSheet('background:#ffffff;')
        self.formula_help.setTextSilent(
            cell_source_text(self.current_section.rows[row], self.col_key(col)))
        return self.formula_help

    def insert_bracket(self, mode):
        """F4-F7 括号插入：pre=公式前插(), cur=插入点插(), cur_sq=插入点插[], end_sq=末尾插[]

        在表格单元格里直接打字时（内联编辑器激活）也生效，插入到光标处；
        [] 内的内容按备注处理，不参与计算。
        """
        # 1) 正在编辑的表格单元格 → 直接改编辑器（textChanged 会同步辅助框与工程量）
        ed = self._cell_editor
        if ed is not None and ed.isVisible() and ed.hasFocus():
            text = ed.text()
            pos = ed.cursorPosition()
            if mode == 'pre':
                ed.setText('()' + text)
                ed.setCursorPosition(1)
            elif mode == 'cur':
                ed.insert('()')
                ed.setCursorPosition(pos + 1)
            elif mode == 'cur_sq':
                ed.insert('[]')
                ed.setCursorPosition(pos + 1)
            elif mode == 'end_sq':
                ed.setText(text + '[]')
                ed.setCursorPosition(len(text) + 1)
            ed.setFocus()
            return
        # 2) 公式辅助框
        editor = self._ensure_formula_edit()
        if editor is None:
            QMessageBox.information(self, APP_NAME, '请先选中"计算公式"列的单元格。')
            return
        cur = editor.textCursor()
        if mode == 'pre':
            editor.setTextCursor(QTextCursor(editor.document()))
            cur = editor.textCursor()
            cur.insertText('()')
            cur.movePosition(QTextCursor.Left, QTextCursor.MoveAnchor, 1)
        elif mode == 'cur':
            pos = cur.position()
            cur.insertText('()')
            cur.setPosition(pos + 1)
        elif mode == 'cur_sq':
            pos = cur.position()
            cur.insertText('[]')
            cur.setPosition(pos + 1)
        elif mode == 'end_sq':
            cur.movePosition(QTextCursor.End)
            cur.insertText('[]')
            cur.movePosition(QTextCursor.Left, QTextCursor.MoveAnchor, 1)
        editor.setTextCursor(cur)
        editor.setFocus()

    # ---------------- 撤销 / 恢复 ----------------
    # 约定：栈里存“改动之前”的状态，撤销时恢复它、并把当前状态压入恢复栈。
    # 公式是边打字边写进模型的，所以连续编辑用 begin_edit()/commit_edit()
    # 只记录一次改动前快照，否则每次按键都算一步、撤销等于没反应。
    def snapshot_state(self):
        import copy
        return copy.deepcopy(self.project.to_dict())

    @staticmethod
    def _state_sig(data):
        try:
            return json.dumps(data, sort_keys=True, ensure_ascii=False)
        except Exception:
            return repr(id(data))

    def push_undo(self, label='编辑', data=None):
        """把改动前的快照压入撤销栈（必须在真正修改模型之前调用）。

        栈里同时记住“改动前选中的节点 id”（sel_before）：
        撤销时如果当前选中的节点在旧快照里已经不存在
        （比如刚用“用分部打新”造出来的副本），就回到 sel_before，
        而不是掉到根目录去。
        """
        if data is None:
            data = self.snapshot_state()
        sig = self._state_sig(data)
        if self._undo_stack and self._undo_stack[-1][2] == sig:
            return False            # 状态没变化，不产生空的撤销步骤
        self._undo_stack.append((label or '编辑', data, sig,
                                 self._current_sel_id(), None))
        if len(self._undo_stack) > 60:
            self._undo_stack.pop(0)
        self._redo_stack.clear()
        return True

    def _current_sel_id(self):
        """当前选中的节点 id（没有就 None）。"""
        return getattr(self.current_section, 'id', None)

    def begin_edit(self, label='编辑'):
        """开始一段连续编辑（如逐字输入公式）：只在第一次记快照。"""
        if self._pending_undo is None:
            self._pending_undo = self.snapshot_state()
            self._pending_label = label

    def commit_edit(self):
        """连续编辑结束：把改动前快照正式压入撤销栈（无实际改动则跳过）。"""
        if self._pending_undo is None:
            return
        data, label = self._pending_undo, self._pending_label
        self._pending_undo = None
        self._pending_label = ''
        if self._state_sig(data) == self._state_sig(self.snapshot_state()):
            return
        self.push_undo(label or '编辑', data)

    def push_undo_coalesce(self, label, gap=1.2):
        """把短时间内的连续同类改动合并成一步（常量框逐字输入用）。"""
        now = time.time()
        if (self._undo_stack and self._undo_stack[-1][0] == label
                and now - getattr(self, '_last_undo_t', 0.0) < gap):
            self._last_undo_t = now
            return False
        ok = self.push_undo(label)
        self._last_undo_t = now
        return ok

    def undo(self):
        self.commit_edit()
        if not self._undo_stack:
            self.status.showMessage('没有可撤销的操作', 2000)
            return
        cur = self.snapshot_state()
        label, data, _sig, sel_before, _sel_after = self._undo_stack.pop()
        # 撤销前的当前选中（= 改动后的节点）留给“恢复”用
        self._redo_stack.append((label, cur, self._state_sig(cur),
                                 sel_before, self._current_sel_id()))
        self._load_project_data(data, prefer_id=sel_before)
        self._dirty = True
        self.status.showMessage('已撤销：' + label, 2500)

    def redo(self):
        self.commit_edit()
        if not self._redo_stack:
            self.status.showMessage('没有可恢复的操作', 2000)
            return
        cur = self.snapshot_state()
        label, data, _sig, sel_before, sel_after = self._redo_stack.pop()
        self._undo_stack.append((label, cur, self._state_sig(cur),
                                 sel_before, sel_after))
        # 恢复时优先回到“改动后”的节点（打新出来的副本等）
        self._load_project_data(data, prefer_id=sel_after or sel_before,
                                prefer_first=True)
        self._dirty = True
        self.status.showMessage('已恢复：' + label, 2500)

    def _load_project_data(self, data, prefer_id=None, prefer_first=False):
        from core.model import Project as PJ
        self.project = PJ.from_dict(data)
        # 保留当前选中分部（按 id 找回）；
        # 当前节点在旧快照里不存在时，退回 prefer_id（改动前选中的节点），
        # 免得撤销一次就跳到根目录。
        # prefer_first=True 时优先用 prefer_id（“恢复”操作用：回到改动后的节点）。
        sid = self._current_sel_id()
        found = self.find_section(sid) if sid else None
        if prefer_id:
            alt = self.find_section(prefer_id)
            if alt is not None and (prefer_first or found is None):
                found = alt
        self.current_section = found or self.project.root
        self.refresh_tree()
        if found:
            self.select_section(found)
        else:
            self.refresh_table()
        self.update_constants_display()

    # ---------------- 自动保存 ----------------
    def ensure_backup_dir(self):
        """V3.6.1：确保备份目录存在——打开软件时自动创建；无法创建时提示用户手动指定。"""
        d = (self.autosave_dir or '').strip()
        if not d:
            return False
        try:
            os.makedirs(d, exist_ok=True)
            return True
        except Exception as e:
            msg = '备份目录无法自动创建：%s（%s），请在「选项配置」里手动指定' % (d, e)
            try:
                QTimer.singleShot(0, lambda m=msg: self.status.showMessage(m, 8000))
            except Exception:
                pass
            return False

    def reset_autosave_timer(self):
        # 启动 / 改设置时都顺手确保默认备份目录已经建好
        self.ensure_backup_dir()
        # 主文件已保存 或 设置了备份目录，均可启用自动保存
        if self.autosave_enabled and (self.current_file or self.autosave_dir):
            self.autosave_timer.start(max(1, self.autosave_min) * 60 * 1000)
        else:
            self.autosave_timer.stop()

    def autosave_tick(self):
        if not self._dirty:
            return
        now = datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
        saved = []
        try:
            if self.current_file:
                self.project.save(self.current_file)
                saved.append('主文件')
        except Exception as e:
            self.status.showMessage('自动保存主文件失败：%s' % e, 4000)
        # 备份目录：另存带时间戳副本，防止主文件被覆盖后无法回溯
        if self.autosave_dir and self.ensure_backup_dir():
            try:
                base = self.project.name or '工程'
                bpath = os.path.join(self.autosave_dir, f'{base}-自动备份-{now}{FILE_EXT}')
                self.project.save(bpath)
                saved.append('备份')
            except Exception as e:
                self.status.showMessage('自动备份失败：%s' % e, 4000)
        if saved:
            self._dirty = False
            self.status.showMessage('自动保存完成[%s] %s' %
                                    ('+'.join(saved), datetime.datetime.now().strftime('%H:%M:%S')), 3000)

    def autosave_settings(self):
        dlg = QDialog(self)
        dlg.setWindowTitle('自动保存设置')
        dlg.setMinimumWidth(480)
        form = QFormLayout(dlg)
        cb = QComboBox()
        cb.addItems(['关闭', '开启'])
        cb.setCurrentIndex(1 if self.autosave_enabled else 0)
        form.addRow('自动保存：', cb)
        sp = QDoubleSpinBox()
        sp.setRange(1, 120)
        sp.setDecimals(0)
        sp.setSingleStep(1)
        sp.setValue(self.autosave_min)
        sp.setSuffix(' 分钟')
        form.addRow('保存间隔：', sp)
        # 备份目录
        dir_row = QHBoxLayout()
        self.ed_autosave_dir = QLineEdit(self.autosave_dir)
        self.ed_autosave_dir.setPlaceholderText('留空则只覆盖主文件；默认 ' + DEFAULT_BACKUP_DIR)
        btn_browse = QPushButton('浏览…')
        def browse():
            d = QFileDialog.getExistingDirectory(dlg, '选择自动保存目录',
                                                  self.ed_autosave_dir.text() or '')
            if d:
                self.ed_autosave_dir.setText(d)
        btn_browse.clicked.connect(browse)
        dir_row.addWidget(self.ed_autosave_dir, 1)
        dir_row.addWidget(btn_browse)
        form.addRow('备份目录：', dir_row)
        lbl = QLabel('说明：默认备份目录为 %s（软件启动会自动创建），不再跟随工程文件所在目录；'
                     '到点时若工程有改动，自动写回主文件并在备份目录生成带时间戳的副本。'
                     % DEFAULT_BACKUP_DIR)
        lbl.setWordWrap(True)
        lbl.setStyleSheet('color:#666;')
        form.addRow(lbl)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText('确定')
        bb.button(QDialogButtonBox.Cancel).setText('取消')
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        form.addRow(bb)
        if dlg.exec_() == QDialog.Accepted:
            self.autosave_enabled = (cb.currentIndex() == 1)
            self.autosave_min = int(sp.value())
            self.autosave_dir = self.ed_autosave_dir.text().strip()
            self.settings.setValue('autosave_enabled', self.autosave_enabled)
            self.settings.setValue('autosave_min', self.autosave_min)
            self.settings.setValue('autosave_dir', self.autosave_dir)
            self.reset_autosave_timer()
            state = '已开启，每 %d 分钟保存一次' % self.autosave_min if self.autosave_enabled else '已关闭'
            if self.autosave_dir:
                state += '，备份目录：' + self.autosave_dir
            self.status.showMessage('自动保存' + state, 4000)

    # ---------------- 其他功能 ----------------
    def view_formula(self):
        """查看当前分部所有公式。"""
        rows = self.current_section.rows
        if not rows:
            QMessageBox.information(self, APP_NAME, '当前分部没有公式。')
            return
        text = '\n'.join('%s、%s：%s' % (r.code, r.name, r.formula) for r in rows)
        dlg = QDialog(self)
        dlg.setWindowTitle('查看公式 - ' + self.current_section.name)
        dlg.resize(760, 520)
        lay = QVBoxLayout(dlg)
        ed = QTextEdit()
        ed.setReadOnly(True)
        ed.setPlainText(text)
        lay.addWidget(ed)
        bb = QDialogButtonBox(QDialogButtonBox.Close)
        bb.rejected.connect(dlg.reject)
        bb.accepted.connect(dlg.accept)
        lay.addWidget(bb)
        dlg.exec_()

    def data_summary(self):
        """分类汇总：V3.7.0 起改为弹窗（右键单元格也能调出来）。"""
        self.tabs.setCurrentIndex(0)
        self.fold_summary(False)

    # ================= V3.7.0：项目选项 / 选项配置 / 报表 =================
    def open_backup_dir(self, *args):
        """打开备份目录（默认 D:\\手算工程量计算书\\bak）。"""
        d = self.autosave_dir or DEFAULT_BACKUP_DIR
        try:
            os.makedirs(d, exist_ok=True)
        except Exception as e:
            QMessageBox.warning(self, APP_NAME,
                                '备份目录无法创建：\n%s\n\n请在“选项配置”里换一个目录。' % e)
            return
        try:
            os.startfile(d)
            self.status.showMessage('已打开备份目录：' + d, 4000)
        except Exception as e:
            QMessageBox.information(self, APP_NAME,
                                    '备份目录：\n%s\n\n（无法自动打开：%s）' % (d, e))

    def _ask_project_password(self, digest):
        """打开带密码的工程时索要密码（最多试 3 次）。"""
        for _ in range(3):
            dlg = QDialog(self)
            dlg.setWindowTitle('请输入工程密码')
            dlg.setMinimumWidth(360)
            f = QFormLayout(dlg)
            ed = QLineEdit()
            ed.setEchoMode(QLineEdit.Password)
            f.addRow('密码：', ed)
            bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
            bb.button(QDialogButtonBox.Ok).setText('确定')
            bb.button(QDialogButtonBox.Cancel).setText('取消')
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            f.addRow(bb)
            ed.setFocus()
            if dlg.exec_() != QDialog.Accepted:
                return False
            if check_password(ed.text(), digest):
                return True
            QMessageBox.warning(self, APP_NAME, '密码不正确，请重试。')
        return False

    def project_options(self, *args):
        """项目选项：工程名称 / 编制单位 / 编制人 / 工程量精度 / 密码。"""
        dlg = ProjectOptionsDialog(self.project, self)
        if dlg.exec_() != QDialog.Accepted:
            return
        dlg.apply()
        self.precision = dlg.sp_precision.value()
        self._set_setting('precision', self.precision)
        self.update_title()
        self.update_file_info()
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('项目选项已保存', 3000)

    def option_config(self, *args):
        """选项配置：回车键效果、显示、注释、定时、快速启动、编辑辅助功能等。"""
        dlg = OptionConfigDialog(self.options, self)
        if dlg.exec_() != QDialog.Accepted:
            return
        opt = dlg.result_options()
        labels = dlg.labels()
        if labels != self.annotation_labels:
            self.annotation_labels = labels
            self._save_json('annotation_labels', labels)
        syms = list(getattr(self, 'custom_symbols', []) or [])
        self.save_options(opt)
        self._save_json('custom_symbols', syms)
        self.apply_option_effects()
        self.status.showMessage('选项配置已保存', 3000)

    def view_report(self, *args):
        """查看报表：先看表格化的报表，确认后再打印或导出表格。"""
        dlg = ReportViewerDialog(self, self)
        dlg.exec_()

    # ---------------- 计算式 / 节点的增删（Ribbon“编辑”组）----------------
    def add_row_at_end(self, *args):
        """添加计算式：在当前分部末尾追加一行（V3.7.3 可自定义数量）。"""
        sec = self.current_section
        if sec is None:
            return
        cap = MAX_ROWS - len(sec.rows)
        if cap <= 0:
            QMessageBox.information(self, APP_NAME,
                                    '已达到最大行数（%d 行），无法继续添加。' % MAX_ROWS)
            return
        n = self._ask_insert_count('添加计算式', 'add_rows_count', cap)
        if n <= 0:
            return
        self.push_undo('添加计算式')
        unit = self._auto_unit_for(sec)
        for _ in range(n):
            row = Row()
            if unit:
                row.unit = unit
            sec.rows.append(row)
        self.project.recalc()
        self.refresh_table()
        self._dirty = True
        r = len(sec.rows) - 1
        if r >= 0:
            self.table.setCurrentCell(r, 0)
        self.status.showMessage('已在末尾添加 %d 行计算式' % n, 2500)

    def _apply_default_rows(self, sec):
        """新建节点时按「选项配置 → 分部 → 默认计算式个数」预置空行。
        V3.7.4：默认从 1 提到 15——新分部打开表格就直接有一片可输入的空行区，
        不用先按回车 / 点“添加计算式”造行（选项里仍可自行调整个数）。"""
        n = int(self.opt('default_rows', 15) or 0)
        unit = self._auto_unit_for(sec)
        for _ in range(max(0, n)):
            r = Row()
            if unit:
                r.unit = unit
            sec.rows.append(r)

    def insert_child_section(self, *args):
        """插入明细：在当前节点下最前面插入一个下一级节点。"""
        sec = self._tree_section()
        if sec is None:
            return
        label = self.project.next_level_of(sec)
        name = self.project.new_child_name(sec)
        self.push_undo('插入' + label)
        new = Section(name, sec)
        self._apply_default_rows(new)
        sec.children.insert(0, new)
        sec.expanded = True
        self.project.recalc()
        self.refresh_tree()
        self.select_section(new)
        self._dirty = True
        self.status.showMessage('已插入%s「%s」' % (label, new.name), 3000)

    # ---------------- 明细子目与节点链接（V3.7.6；V3.7.7 插入时不再问链接） ------
    def insert_detail_node(self, *args):
        """插入明细子目：在当前节点下新建一个「明细」节点（自动编号）。

        V3.7.7：插入时不再弹链接输入框，直接建好就能填；
        个别节点确要挂链接时，右键「设置链接…」随时可设。
        """
        sec = self._tree_section()
        if sec is None:
            return
        used = [c.name for c in sec.children]
        name = self.project._pick_name('明细', used)
        self.push_undo('插入明细子目')
        new = Section(name, sec)
        new.is_detail = True          # V5.1：明细子目每一格都能写公式
        self._apply_default_rows(new)
        # V3.9.1：新建明细子目自动带一列「构件数量」——只加到这个分部，
        # 项目默认 9 列不变，已有分部也不受影响。
        added_qty = self.project.ensure_detail_qty(new)
        sec.children.insert(0, new)
        sec.expanded = True
        self.project.recalc()
        self.refresh_tree()
        self.select_section(new)
        self._dirty = True
        self.status.showMessage(
            '已插入明细子目「%s」，可直接填写%s' % (
                new.name, '（已自动加「构件数量」列）' if added_qty else ''), 3000)

    def set_section_link(self, *args):
        """为当前导航节点设置链接（网址 http(s)://… 或本地文件路径）。"""
        sec = self._tree_section()
        if sec is None:
            return
        link, ok = QInputDialog.getText(
            self, '设置链接', '链接（网址或文件路径）：',
            QLineEdit.Normal, getattr(sec, 'link', ''))
        if not ok:
            return
        self.push_undo('设置链接')
        sec.link = link.strip()
        self.refresh_tree()
        self._dirty = True
        if sec.link:
            self.status.showMessage('已为「%s」设置链接（右键「打开链接」可打开）'
                                    % sec.name, 4000)
        else:
            self.status.showMessage('已清除「%s」的链接' % sec.name, 3000)

    def open_section_link(self, *args):
        """用系统默认程序打开当前节点挂的链接。"""
        sec = self._tree_section()
        if sec is None:
            return
        link = (getattr(sec, 'link', '') or '').strip()
        if not link:
            QMessageBox.information(self, APP_NAME, '该节点还没有设置链接。')
            return
        from PyQt5.QtCore import QUrl
        from PyQt5.QtGui import QDesktopServices
        if os.path.exists(link):
            url = QUrl.fromLocalFile(link)      # 本地文件 / 文件夹
        else:
            url = QUrl(link)                    # 网址（补全省略的 scheme）
            if url.scheme() not in ('http', 'https', 'ftp', 'file'):
                url = QUrl('http://' + link)
        if not QDesktopServices.openUrl(url):
            QMessageBox.warning(self, APP_NAME, '无法打开链接：\n%s' % link)

    def clear_section_link(self, *args):
        sec = self._tree_section()
        if sec is None or not getattr(sec, 'link', ''):
            return
        self.push_undo('清除链接')
        sec.link = ''
        self.refresh_tree()
        self._dirty = True
        self.status.showMessage('已清除「%s」的链接' % sec.name, 3000)

    def _section_level_depth(self, sec):
        """插入/添加“分部”时用的层级深度。

        在单位工程下 → 直接插分部工程；已经在分部工程或更深 → 用下一级
        （保证节点的层级名和它在树里的实际深度始终一致）。
        """
        d = 0 if sec.parent is None else sec.depth()
        if d == 1:
            return 2            # 单位工程 → 分部工程
        return d + 1

    def _insert_level_section(self, sec, at_end=False):
        """在 sec 下插入一个分部层级的节点（at_end=True 时追加到末尾）。"""
        depth = self._section_level_depth(sec)
        label = self.project.level_name(depth)
        used = [c.name for c in sec.children]
        name = self.project._pick_name(label, used)
        self.push_undo(('添加' if at_end else '插入') + label)
        new = Section(name, sec)
        self._apply_default_rows(new)
        if at_end:
            sec.children.append(new)
        else:
            sec.children.insert(0, new)
        sec.expanded = True
        self.project.recalc()
        self.refresh_tree()
        self.select_section(new)
        self._dirty = True
        self.status.showMessage('已%s%s「%s」' % ('添加' if at_end else '插入',
                                              label, new.name), 3000)

    def insert_section_node(self, *args):
        """插入分部：在当前节点下最前面插入一个分部层级的节点。"""
        sec = self._tree_section()
        if sec is None:
            return
        self._insert_level_section(sec, at_end=False)

    def add_section_node(self, *args):
        """添加分部：在当前节点下末尾追加一个分部层级的节点。"""
        sec = self._tree_section()
        if sec is None:
            return
        self._insert_level_section(sec, at_end=True)

    def duplicate_section(self, *args):
        """用分部打新：以当前节点为模板复制一份（内容含下级与数据行）。

        树里没选中节点时，退回到“表格当前所在的节点”，保证工具栏按钮随时可用；
        打新后自动切到新节点并把表格滚回第一行，让结果直接出现在表格里。
        """
        sec = self._tree_section() or getattr(self, 'current_section', None)
        if sec is None:
            self.status.showMessage('请先在项目结构里选中要打新的节点', 3000)
            return
        is_book = self.project.is_book(sec)
        if not is_book and sec.parent is None:
            self.status.showMessage('该节点没有上级，无法打新', 3000)
            return
        new = self._clone_section(sec)
        self.push_undo('用分部打新')
        if is_book:
            new.parent = None
            new.name = self._unique_book_name(new.name)
            self.project.books.append(new)
        else:
            parent = sec.parent
            new.parent = parent
            new.name = self._unique_child_name(parent, new.name)
            try:
                idx = parent.children.index(sec) + 1
            except ValueError:
                idx = len(parent.children)
            parent.children.insert(idx, new)
        self.project.recalc()
        self.refresh_tree()
        self.select_section(new)
        try:
            self.table.scrollToTop()
        except Exception:
            pass
        self._dirty = True
        n_rows = len(getattr(new, 'rows', []) or [])
        n_kids = len(getattr(new, 'children', []) or [])
        self.status.showMessage(
            '已按「%s」打新为「%s」：%d 条计算式、%d 个下级节点，表格已切到新节点'
            % (sec.name, new.name, n_rows, n_kids), 6000)

    def split_section_at_row(self, *args):
        """分部打断（V3.7.4）：在表格当前行把本分部截成两段——

        本行起以下各行归入紧随其后的新分部，不用再去项目结构窗口里
        新建节点、再手动搬数据。打断后自动切到新分部继续填写。
        """
        sec = self.current_section
        if sec is None:
            return
        rows = sec.rows
        row = self.table.currentRow()
        if len(rows) == 0:
            QMessageBox.information(self, APP_NAME, '当前分部没有计算行，无需打断。\n'
                                    '要新增分部请在左侧导航栏右键「新建下一级 / 新建同级」。')
            return
        if row < 0:
            row = 0
        if row == 0:
            QMessageBox.information(self, APP_NAME,
                                    '请先把光标点到要打断的行上（该行起以下各行归入新分部）。\n'
                                    '第一行打断会让原分部一行不剩，请从第二行起打断。')
            return
        if row >= len(rows):
            QMessageBox.information(self, APP_NAME,
                                    '光标在最后一行之后，以下没有可拆走的行。\n'
                                    '要往后补一个新分部请在左侧导航栏右键「新建同级」。')
            return
        name, ok = QInputDialog.getText(
            self, '分部打断',
            '在第 %d 行打断「%s」：本行起以下 %d 行将归入新分部。\n新分部名称：'
            % (row + 1, sec.name, len(rows) - row),
            QLineEdit.Normal, sec.name)
        if not ok:
            return
        name = name.strip() or sec.name
        self.push_undo('分部打断')
        new = Section(name)
        if self.project.is_book(sec):
            new.parent = None
            new.name = self._unique_book_name(name)
            try:
                idx = self.project.books.index(sec) + 1
            except ValueError:
                idx = len(self.project.books)
            self.project.books.insert(idx, new)
        else:
            parent = sec.parent
            new.parent = parent
            new.name = self._unique_child_name(parent, name)
            try:
                idx = parent.children.index(sec) + 1
            except ValueError:
                idx = len(parent.children)
            parent.children.insert(idx, new)
        new.rows = rows[row:]
        sec.rows = rows[:row]
        col = self.table.currentColumn()
        self.project.recalc()
        self.refresh_tree()
        self.refresh_table()
        self.select_section(new)
        try:
            self.table.setCurrentCell(0, max(0, min(col, self.table.columnCount() - 1)))
        except Exception:
            pass
        self._dirty = True
        self.status.showMessage(
            '已在该行打断：「%s」保留前 %d 行，「%s」接续后 %d 行，已切到新分部'
            % (sec.name, len(sec.rows), new.name, len(new.rows)), 6000)

    def insert_annotation_label(self, *args):
        """注释标签：往当前行的备注里插入一个注释标记。"""
        labels = list(self.annotation_labels or [])
        menu = QMenu(self)
        if labels:
            for lab in labels:
                menu.addAction('[%s]' % lab,
                               lambda checked=False, l=lab: self._append_note_tag(l))
            menu.addSeparator()
        menu.addAction('自定义标签…', self.insert_note_tag)
        menu.exec_(QCursor.pos())

    def _append_note_tag(self, label):
        row = self.table.currentRow()
        if row < 0 or row >= len(self.current_section.rows):
            QMessageBox.information(self, APP_NAME, '请先选中一行。')
            return
        self.push_undo('注释标签')
        r = self.current_section.rows[row]
        tag = '[%s]' % label
        r.remark = (r.remark + ' ' if r.remark else '') + tag
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('已插入注释标签 %s' % tag, 2500)

    # ---------------- 选项的即时效果 ----------------
    def ensure_cell_filter(self, delegate=None):
        """拿到（并缓存）单元格编辑器的事件过滤器。"""
        f = getattr(self, '_cell_filter', None)
        if f is None:
            f = CellEditorFilter(self, delegate, self)
            self._cell_filter = f
        elif delegate is not None:
            f.delegate = delegate
        return f

    def set_helper_visible(self, on=True):
        """显示 / 隐藏公式辅助输入栏。"""
        dock = getattr(self, 'formula_dock', None)
        if dock is None:
            return
        dock.setVisible(bool(on))

    def set_ribbon_expanded(self, on=True):
        """展开 / 收起 Ribbon 的按钮区（只保留页签行）。"""
        r = getattr(self, 'ribbon', None)
        if r is None:
            return
        try:
            r.set_expanded(bool(on))
        except Exception:
            for name, page in r.pages.items():
                page.setVisible(bool(on) and name == r.current_page)
            r.updateGeometry()

    def apply_note_color(self):
        """把「选项配置 → 注释颜色」应用到备注列。"""
        try:
            self.refresh_table()
        except Exception:
            pass

    def widen_brackets(self, text):
        """「加宽括号」：显示时把半角括号换成全角，方便阅读（不改动数据）。"""
        if not text or not self.opt('wide_bracket', False):
            return text
        for a, b in (('(', '（'), (')', '）'), ('[', '［'), (']', '］')):
            text = text.replace(a, b)
        return text

    def _ref_code_tip(self, row, sec):
        """「自动显示引用代码工程量注释」：备注里提到别的行编号时，
        把被引用行的工程量作为提示显示出来（只提示，不改数据）。"""
        if not self.opt('show_ref_code', True):
            return ''
        text = ((getattr(row, 'remark', '') or '') + ' ' +
                (getattr(row, 'formula', '') or ''))
        if not text.strip():
            return ''
        rows = getattr(sec, 'rows', []) or []
        tips = []
        for other in rows:
            if other is row:
                continue
            code = (getattr(other, 'code', '') or '').strip()
            if len(code) < 2 or code not in text:
                continue
            if other.no_count or other.value is None:
                tips.append('%s：未计入' % code)
            else:
                tips.append('%s：%s' % (code, fmt_num(
                    other.value,
                    precision_for_unit(other.unit, self.precision))))
        if not tips:
            return ''
        return '引用代码工程量：' + '；'.join(tips)

    def _auto_unit_for(self, sec):
        """「分部单位自动应用到计算式」：从分部名称末尾认出单位
        （如“回填土 m3”），新建计算式时自动带上该单位。"""
        if not self.opt('auto_unit', True) or sec is None:
            return ''
        name = (getattr(sec, 'name', '') or '').strip()
        if not name:
            return ''
        for u in sorted(UNIT_LIST, key=len, reverse=True):
            if not u:
                continue
            if name.endswith(u):
                return u
        return ''

    def summary_scope_only_cur(self):
        """汇总弹窗里“仅当前分部（含下级）”的勾选状态（查看报表也要用）。"""
        try:
            return bool(self.summary_panel.only_cur.isChecked())
        except Exception:
            return False

    def summary_scope_unit_next(self):
        """汇总弹窗里“仅当前单位工程的下一级”的勾选状态（查看报表也要用）。"""
        try:
            return bool(self.summary_panel.only_next.isChecked())
        except Exception:
            return False

    def schedule_summary_refresh(self):
        """数据变化后延时刷新汇总（弹窗开着才刷）。"""
        if not hasattr(self, 'summary_panel') or getattr(self, '_sum_folded', True):
            return
        if getattr(self, '_sum_timer', None) is None:
            self._sum_timer = QTimer(self)
            self._sum_timer.setSingleShot(True)
            self._sum_timer.timeout.connect(self._refresh_summary_now)
        self._sum_timer.start(280)

    def _refresh_summary_now(self):
        try:
            self.summary_panel.refresh()
        except Exception:
            pass
        try:
            if self._unit_summary_active():
                self.unit_summary.refresh()
        except Exception:
            pass

    def export_number_format(self):
        """导出纯数字格式（每行工程量，便于复制到其他软件）。"""
        self.project.recalc()
        lines = []
        for sec in self.project.all_sections():
            for r in sec.rows:
                if not r.no_count and r.value is not None:
                    lines.append(str(round(r.value, precision_for_unit(r.unit, self.precision))))
        if not lines:
            QMessageBox.information(self, APP_NAME, '暂无可导出的数值。')
            return
        from PyQt5.QtWidgets import QApplication as QA
        QA.clipboard().setText('\n'.join(lines))
        self.status.showMessage('已复制 %d 个数字到剪贴板' % len(lines), 4000)

    def show_number_format(self):
        QMessageBox.information(self, APP_NAME,
                                '数字格式规则（V2.2 起按单位自动决定）：\n\n'
                                '  m、m2、m3、kg     → 保留 2 位小数\n'
                                '  t（吨）           → 保留 3 位小数\n'
                                '  个、块、套、处、台、组 → 取整\n'
                                '  其他单位           → 默认 3 位小数\n\n'
                                '表格、打印预览与导出的 Excel 均按此规则显示。')

    def rmb_convert(self):
        """把选中行的工程量转换为人民币大写，写入备注。"""
        rows = sorted({idx.row() for idx in self.table.selectedIndexes()})
        if not rows:
            QMessageBox.information(self, APP_NAME, '请先选中要转换的行。')
            return
        def to_rmb(n):
            units = '零壹贰叁肆伍陆柒捌玖'
            parts = '元拾佰仟万拾佰仟亿'
            n = round(n, 2)
            integer = int(n)
            decimal = int(round((n - integer) * 100))
            if integer == 0:
                s = '零'
            else:
                digits = str(integer)
                s = ''
                for i, d in enumerate(digits):
                    s += units[int(d)] + parts[len(digits) - 1 - i]
            if decimal:
                s += '点' + units[decimal // 10] + units[decimal % 10]
            else:
                s += '整'
            return s
        cnt = 0
        self.push_undo('人民币大写')
        for r in rows:
            if r < len(self.current_section.rows):
                row = self.current_section.rows[r]
                if row.value is not None:
                    row.remark = (row.remark + ' ' if row.remark else '') + to_rmb(row.value)
                    cnt += 1
        self.refresh_table()
        self._dirty = True
        self.status.showMessage('已为 %d 行追加人民币大写' % cnt, 4000)

    def setup_file_assoc(self):
        """把 .gcls 工程文件关联到本程序（资源管理器显示本软件图标、双击即打开）。"""
        if not current_exe():
            QMessageBox.information(self, '工程文件图标',
                                    '当前是以源码方式运行，文件关联只在打包后的 exe 中生效。\n\n'
                                    '打包成 exe 后，首次运行会自动关联；换过存放目录后'
                                    '再点一次此按钮即可重新指向。')
            return
        ok, info = register_file_assoc()
        if ok:
            QMessageBox.information(
                self, '工程文件图标',
                '已设置完成。\n\n工程文件（*%s）将显示为本软件图标，双击即用本程序打开。\n\n'
                '当前程序：%s\n\n'
                '（若资源管理器里图标还是旧的，按 F5 刷新一下，或注销后重新登录。）'
                % (FILE_EXT, info))
        else:
            QMessageBox.warning(self, '设置失败', '未能写入文件关联：\n%s' % info)

    # ---------------- 自动更新（V5.2）----------------
    def _set_option(self, key, value):
        """单独改一项选项并立刻落盘（不影响其它项）。"""
        d = dict(self.options)
        d[key] = value
        try:
            self.save_options(d)
        except Exception:
            pass

    def _start_update_check(self, silent=False):
        """发起一次更新检查。

        ``silent=True``（启动后自动检查）：失败不弹窗，只在状态栏提示，
        免得用户正干活被一个弹窗打断；
        ``silent=False``（手动点「检查更新」）：有结果都给明确提示。
        """
        if getattr(self, '_update_checking', False):
            return
        self._update_checking = True
        dlg = None
        if not silent:
            dlg = CheckProgressDialog(self, '正在检查更新…')
            dlg.show()
        checker = updater.UpdateChecker(APP_VER, parent=self)
        self._update_checker = checker

        def _finish():
            self._update_checking = False
            if dlg is not None:
                try:
                    dlg.close()
                except Exception:
                    pass

        def _on_new(info):
            _finish()
            if (self.opt('update_ignored', '') or '').strip() == info.tag:
                return                      # 这个版本用户手动忽略过
            self._show_update_dialog(info)

        def _on_none():
            _finish()
            if not silent:
                QMessageBox.information(
                    self, APP_NAME, '当前已是最新版本（V%s）。' % APP_VER)

        def _on_fail(msg):
            _finish()
            if not silent:
                QMessageBox.warning(self, APP_NAME, '检查更新失败：\n%s' % msg)
            else:
                try:
                    self.status.showMessage('检查更新失败：%s' % msg, 5000)
                except Exception:
                    pass

        checker.checked.connect(_on_new)
        checker.no_update.connect(_on_none)
        checker.failed.connect(_on_fail)
        checker.check()

    def check_update_manual(self, *args):
        """Ribbon「检查更新」/ 选项配置里的「立即检查更新」。"""
        self._start_update_check(silent=False)

    def _auto_check_update(self):
        """启动后延时静默检查一次（选项里可以关掉）。"""
        if not self.opt('auto_check_update', True):
            return
        self._start_update_check(silent=True)

    def _show_update_dialog(self, info):
        dlg = UpdateDialog(info, APP_VER, self, on_finish=self._on_update_finished)
        self._update_dialog = dlg
        dlg.show()
        if self.opt('auto_download_update', False):
            try:
                dlg.start_download()
            except Exception:
                pass

    def _on_update_finished(self, ignore=''):
        if ignore:
            self._set_option('update_ignored', ignore)
            try:
                self.status.showMessage('已忽略版本 %s 的更新提示' % ignore, 5000)
            except Exception:
                pass

    def show_about(self):
        QMessageBox.about(self, APP_NAME,
                          '<h2>工程量计算书 V%s</h2>' % APP_VER +
                          '<p>一款手算工程量计算书工具，支持手写公式、备注、报表与导出 WPS 表格。</p>'
                          '<p>功能：多个单项工程、可自定义层级（单位/分部/分项工程）、'
                          '公式自动计算与校核、公式与辅助框同色对照、钢筋与工程符号、'
                          '单位下拉与按单位自动定小数位、自定义常量（三列，含说明）、'
                          '按编号/项目名称/部位/分部/单位分类汇总并可导出、'
                          '行/列/单元格填充色、默认自动行高列宽、撤销与恢复、查找定位、'
                          '面板可收起、删除全部数据、'
                          '纸张大小可选（跟随打印机支持的纸型）、报表打印预览与直接打印、'
                          'Excel/WPS 导出、自动保存与备份。</p>')

    def show_feedback_group(self):
        """入群反馈：QQ 群 763124073。打开弹窗即自动复制群号，
        并可一键尝试拉起 QQ 加群卡片（没装 QQ 时给出手动加群提示）。"""
        group_no = '763124073'
        # 一进弹窗就把群号放到剪贴板，用户直接去 QQ 粘贴即可
        QApplication.clipboard().setText(group_no)
        dlg = QDialog(self)
        dlg.setWindowTitle('入群反馈 - 工程量计算书')
        dlg.setModal(True)
        lay = QVBoxLayout(dlg)
        lay.setSpacing(10)
        tip = QLabel(
            '<div style="line-height:150%">'
            '<p style="font-size:11pt"><b>欢迎加入用户群反馈问题与建议</b></p>'
            f'<p>QQ 群号：<b style="font-size:14pt;color:#c0392b">{group_no}</b>'
            '&nbsp;&nbsp;<span style="color:#7a828c">（已自动复制，去 QQ 粘贴即可）</span></p>'
            '<p style="color:#7a828c">加群后可以：反馈使用中遇到的问题、提功能建议、'
            '获取最新版本与使用技巧。</p>'
            '</div>')
        tip.setTextFormat(Qt.RichText)
        tip.setWordWrap(True)
        lay.addWidget(tip)
        btns = QHBoxLayout()
        btn_open = QPushButton('打开 QQ 加群')
        btn_copy = QPushButton('复制群号')
        btn_close = QPushButton('关闭')
        btn_open.setDefault(True)

        def try_open():
            url = QUrl('mqqapi://card/show_pslcard?src_type=internal&version=1'
                       '&uin=%s&card_type=group&source=qrcode' % group_no)
            if not QDesktopServices.openUrl(url):
                QMessageBox.information(
                    dlg, '未能打开 QQ',
                    '没有检测到 QQ（或未响应）。\n群号 %s 已复制到剪贴板，'
                    '请打开 QQ 手动搜索群号加群。' % group_no)

        def do_copy():
            QApplication.clipboard().setText(group_no)
            self.status.showMessage('群号 %s 已复制' % group_no, 2500)

        btn_open.clicked.connect(try_open)
        btn_copy.clicked.connect(do_copy)
        btn_close.clicked.connect(dlg.accept)
        btns.addStretch(1)
        btns.addWidget(btn_open)
        btns.addWidget(btn_copy)
        btns.addWidget(btn_close)
        lay.addLayout(btns)
        dlg.setMinimumWidth(380)
        dlg.exec_()

    def show_formula_help(self):
        self.tabs.setCurrentIndex(2)

    def show_functions(self):
        """“插入函数”旧入口，保留为打开函数面板。"""
        self.show_function_picker()

    def _place_popup(self, dlg, btn=None):
        """把弹出面板放到按钮下方；下方空间不够则放到上方，并保证不出屏幕。"""
        if btn is not None:
            pos = btn.mapToGlobal(QPoint(0, btn.height()))
            scr = QApplication.screenAt(btn.mapToGlobal(QPoint(0, 0))) or QApplication.primaryScreen()
            screen = scr.availableGeometry()
            x = min(pos.x(), screen.right() - dlg.width() - 8)
            y = pos.y() if pos.y() + dlg.height() < screen.bottom() else pos.y() - btn.height() - dlg.height()
            dlg.move(max(screen.left(), x), max(screen.top(), y))
        else:
            c = self.mapToGlobal(self.rect().center())
            dlg.move(max(0, c.x() - dlg.width() // 2), max(0, c.y() - dlg.height() // 2))

    def show_function_picker(self):
        """弹出函数面板：点选 abs/sqrt/round/power/sin/max… 直接插入公式。"""
        s = self.sender()
        btn = s if isinstance(s, QWidget) else None
        dlg = FunctionPicker(self.insert_function, self)
        dlg.adjustSize()
        self._place_popup(dlg, btn)
        dlg.show()
        self._func_picker = dlg

    def closeEvent(self, event):
        # 测试模式（CALCBOOK_NO_RESTORE=1）：不写回界面设置、不弹保存提示，
        # 免得自动化测试把用户的窗口尺寸 / 面板宽度 / 自适应开关改掉
        test_mode = bool(os.environ.get('CALCBOOK_NO_RESTORE'))
        if not test_mode:
            self.settings.setValue('precision', self.precision)
            self.settings.setValue('row_autofit', bool(self._row_autofit))
            self.settings.setValue('col_autofit', bool(self._col_autofit))
            if hasattr(self, 'left_split'):
                self.settings.setValue('left_split_sizes', self.left_split.sizes())
                if not getattr(self, '_const_folded', False):
                    self.settings.setValue('const_h', self.const_box.height())
            if hasattr(self, 'main_split'):
                self.settings.setValue('main_left_w', self._left_width)
                self.settings.setValue('main_sum_w', self._sum_width)
            # V3.7.0：记住上次关闭窗口大小及位置（选项配置 → 快速启动）
            if self.opt('save_geometry', True):
                try:
                    self.settings.setValue('win_geometry', self.saveGeometry())
                except Exception:
                    pass
            if getattr(self, 'current_section', None) is not None:
                self.settings.setValue('last_section', self.current_section.id)
        if self._dirty and self.current_file and not test_mode:
            ret = QMessageBox.question(self, APP_NAME, '当前工程有未保存的修改，是否保存？',
                                       QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel)
            if ret == QMessageBox.Cancel:
                event.ignore()
                return
            if ret == QMessageBox.Yes:
                self.save_project()
        event.accept()

    def open_project(self, path=None):
        """打开工程（覆盖原定义以补充自动保存重置）。"""
        if not path:
            path, _ = QFileDialog.getOpenFileName(
                self, '打开工程', '',
                '工程量计算书工程 (*%s *.json);;工程文件 (*%s);;所有文件 (*)' % (FILE_EXT, FILE_EXT))
        if not path:
            return
        try:
            self.project = Project.load(path)
            if (self.project.name or '').strip() in ('', '未命名工程'):
                self.project.name = self.name_from_path(path)
            # V3.7.0：工程设了密码时，打开前先要密码
            digest = (self.project.info or {}).get('password')
            if digest and not self._ask_project_password(digest):
                self.status.showMessage('密码不正确，已取消打开', 4000)
                return
            self.current_file = path
            self.current_section = self.project.root
            # 根节点常常是空壳（数据在下级分部/分项），自动跳到内容最多的节点，
            # 否则一打开工作区一片空白，容易被当成“数据丢了”
            self.current_section = (self._pick_section_with_rows(None)
                                   or self.project.root)
            self._dirty = False
            self._undo_stack.clear()
            self._redo_stack.clear()
            self._pending_undo = None
            self.update_title()
            self.refresh_tree()
            self.refresh_table()
            # 工程文件里存的列宽常常偏大（上次是别的窗口宽度下排的），
            # 自动列宽开启时重新排一次，直接铺满当前工作区，不留横向滚动条
            if getattr(self, '_col_autofit', False):
                QTimer.singleShot(0, self._safe_auto_size)
            self.reset_autosave_timer()
            self.remember_file(path)
            self.add_recent(path)
            self.status.showMessage(f'已打开 {path}', 4000)
        except Exception as e:
            QMessageBox.critical(self, '打开失败', str(e))


def main():
    # 与 Delphi/VCL 程序行为一致：不做 Qt 高 DPI 自动缩放，
    # 由 Windows 统一做位图虚拟化，保证在不同缩放比例的屏幕上控件尺寸一致，
    # 不会出现"图标文字随屏幕变化、忽大忽小"的问题。

    # 全局异常钩子：打包成 exe 后没有控制台，未处理异常写日志文件方便排查
    def _excepthook(tp, val, tb):
        try:
            with open(LOG_FILE, 'a', encoding='utf-8') as f:
                f.write('\n[%s] 未处理异常\n' % time.strftime('%Y-%m-%d %H:%M:%S'))
                traceback.print_exception(tp, val, tb, file=f)
        except Exception:
            pass
        try:
            sys.__excepthook__(tp, val, tb)
        except Exception:
            pass
    sys.excepthook = _excepthook

    app = QApplication(sys.argv)
    app.setFont(QFont('微软雅黑', 10))
    # 所有弹窗的 OK / Cancel 等按钮统一显示中文
    app._calcbook_i18n_filter = DialogButtonI18nFilter(app)
    app.installEventFilter(app._calcbook_i18n_filter)
    # 任务栏使用本程序自己的图标与分组（否则会跟 python.exe 混在一起）
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            'CalcBook.Software.%s' % APP_VER)
    except Exception:
        pass
    # 双击工程文件启动时，Windows 会把文件路径作为第一个参数传进来
    arg_file = ''
    for a in sys.argv[1:]:
        if a and not a.startswith('-') and a.lower().endswith(FILE_EXT):
            arg_file = a
            break
    w = MainWindow(app)
    if arg_file and os.path.isfile(arg_file):
        w.open_project(arg_file)
    w.show()
    sys.exit(app.exec_())


if __name__ == '__main__':
    main()
