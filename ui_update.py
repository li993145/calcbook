# -*- coding: utf-8 -*-
"""自动更新的界面：检查中提示 + 发现新版本后的更新对话框。

更新流程（用户视角）：
    启动/手动点「检查更新」 → 检查中提示 → 有新版则弹出更新对话框
    → 点「下载并安装」 → 下载（带进度） → SHA256 校验 → 点「重启并安装」
    → 程序退出，外部批处理替换 exe 并重新拉起。

对话框一律**非模态**：用 ``show()`` 而不是 ``exec_()``，避免在自动检查
时把主界面卡死（跟「分类汇总」那次踩的坑同源）。
"""

import os
import tempfile

from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtWidgets import (
    QApplication, QDialog, QDialogButtonBox, QHBoxLayout, QLabel,
    QMessageBox, QProgressBar, QPushButton, QTextEdit, QVBoxLayout
)

from core import updater

APP_TITLE = 'CalcBook'


class CheckProgressDialog(QDialog):
    """“正在检查更新…”的轻量提示框（不确定态进度条）。"""

    def __init__(self, parent=None, text='正在检查更新…'):
        super().__init__(parent)
        self.setWindowTitle('检查更新')
        self.setWindowFlag(Qt.WindowContextHelpButtonHint, False)
        self.setFixedSize(320, 118)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(9)
        self.label = QLabel(text)
        self.label.setAlignment(Qt.AlignCenter)
        lay.addWidget(self.label)
        self.bar = QProgressBar()
        self.bar.setRange(0, 0)          # 不确定态
        self.bar.setTextVisible(False)
        self.bar.setFixedHeight(14)
        lay.addWidget(self.bar)

    def set_text(self, text):
        self.label.setText(text)


class UpdateDialog(QDialog):
    """发现新版本 → 展示信息、下载、校验、重启安装。"""

    def __init__(self, info, current_ver='', parent=None, on_finish=None):
        super().__init__(parent)
        self.info = info
        self.current_ver = current_ver
        self.on_finish = on_finish
        self._downloader = None
        self._downloaded = ''
        self._verifying = False
        self._installing = False      # 已经点了「重启并安装」→ 别再删更新包
        self._dest = ''

        self.setWindowTitle('发现新版本')
        self.setWindowFlag(Qt.WindowContextHelpButtonHint, False)
        self.setMinimumSize(560, 460)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(9)

        # —— 版本对比 ——
        head = QLabel(
            '<h3 style="color:#2f5597; margin:0;">发现新版本 V%s</h3>' % info.version_text)
        head.setTextFormat(Qt.RichText)
        lay.addWidget(head)

        self.lbl_from = QLabel('当前版本：V%s　　最新版本：<b>V%s</b>'
                               % (updater.version_text(updater.parse_version(current_ver)) or '?',
                                  info.version_text))
        lay.addWidget(self.lbl_from)

        # —— 更新说明 ——
        lay.addWidget(QLabel('更新内容：'))
        self.txt_notes = QTextEdit()
        self.txt_notes.setReadOnly(True)
        self.txt_notes.setPlainText(updater.clean_notes(info.notes))
        self.txt_notes.setMinimumHeight(170)
        lay.addWidget(self.txt_notes, 1)

        # —— 下载状态 ——
        self.bar = QProgressBar()
        self.bar.setRange(0, 100)
        self.bar.setValue(0)
        self.bar.setTextVisible(True)
        self.bar.setFormat('%p%')
        self.bar.hide()
        lay.addWidget(self.bar)

        self.lbl_status = QLabel('')
        self.lbl_status.setWordWrap(True)
        lay.addWidget(self.lbl_status)

        # —— 按钮 ——
        row = QHBoxLayout()
        self.btn_ignore = QPushButton('忽略此版本')
        self.btn_ignore.clicked.connect(self._ignore)
        self.btn_later = QPushButton('稍后再说')
        self.btn_later.clicked.connect(self.close)
        self.btn_main = QPushButton('下载并安装')
        self.btn_main.setDefault(True)
        self.btn_main.clicked.connect(self.start_download)
        row.addWidget(self.btn_ignore)
        row.addStretch(1)
        row.addWidget(self.btn_later)
        row.addWidget(self.btn_main)
        lay.addLayout(row)

        self.btn_install = QPushButton('重启并安装')
        self.btn_install.setDefault(True)
        self.btn_install.clicked.connect(self._install)
        self.btn_install.hide()
        row2 = QHBoxLayout()
        row2.addStretch(1)
        row2.addWidget(self.btn_install)
        lay.addLayout(row2)

    # ---------------- 下载 ----------------
    def start_download(self):
        """开始下载更新包（按钮点「下载并安装」，或开了自动下载时自动调用）。"""
        if self._dl is not None and getattr(self._dl, '_reply', None) is not None:
            return
        if not self.info.url:
            QMessageBox.warning(self, APP_TITLE, '这个版本没有提供 exe 安装包。')
            return
        target = updater.current_exe_path()
        # 下载到临时目录，文件名跟目标 exe 一致（替换时保持文件名不变）
        base = os.path.basename(target) if target else 'CalcBook-update.exe'
        self._dest = os.path.join(tempfile.gettempdir(), base + '.new')
        try:
            self._dl = updater.Downloader(self.info.url, self._dest, self)
        except Exception as e:
            QMessageBox.warning(self, APP_TITLE, '无法开始下载：%s' % e)
            return
        self._dl.progress.connect(self._on_progress)
        self._dl.finished.connect(self._on_downloaded)
        self._dl.failed.connect(self._on_failed)
        self.btn_main.setEnabled(False)
        self.btn_ignore.setEnabled(False)
        self.bar.setValue(0)
        self.bar.show()
        self.lbl_status.setText('正在下载…')
        self._dl.start()

    def _on_progress(self, received, total):
        if total > 0:
            self.bar.setRange(0, 100)
            self.bar.setValue(int(received * 100 / total))
            self.lbl_status.setText('正在下载… 已下载 %.1f MB / %.1f MB'
                                    % (received / 1048576.0, total / 1048576.0))
        else:
            self.bar.setRange(0, 0)
            self.lbl_status.setText('正在下载… 已下载 %.1f MB'
                                    % (received / 1048576.0))

    def _on_failed(self, msg):
        self.bar.hide()
        self.bar.setRange(0, 100)
        self.btn_main.setEnabled(True)
        self.btn_ignore.setEnabled(True)
        self.lbl_status.setText('')
        QMessageBox.warning(self, APP_TITLE, msg)

    def _on_downloaded(self, path):
        self._downloaded = path
        self.bar.setRange(0, 100)
        self.bar.setValue(100)
        want = (self.info.sha256 or '').lower()
        if want:
            self.lbl_status.setText('正在校验文件…')
            QApplication.processEvents()
            got = updater.sha256_file(path)
            if got != want:
                self.bar.hide()
                self.btn_main.setEnabled(True)
                self.btn_ignore.setEnabled(True)
                self.lbl_status.setText('')
                try:
                    os.remove(path)
                except Exception:
                    pass
                QMessageBox.warning(
                    self, APP_TITLE,
                    '更新包校验未通过，已放弃本次更新。\n\n'
                    '期望 SHA256：%s\n实际 SHA256：%s\n\n'
                    '请到发布页手动下载：%s' % (want, got, self.info.page))
                return
            self.lbl_status.setText('下载完成，SHA256 校验通过。')
        else:
            self.lbl_status.setText('下载完成。（这个版本没有提供校验值，未做完整性校验）')
        self.btn_main.hide()
        self.btn_install.show()
        self.btn_install.setFocus()

    # ---------------- 安装 ----------------
    def _install(self):
        target = updater.current_exe_path()
        if not target:
            QMessageBox.information(
                self, APP_TITLE,
                '当前是源码运行模式，没有可替换的 exe 文件。\n'
                '请到发布页手动下载新版本：\n%s' % self.info.page)
            return
        ok, msg = updater.apply_update(self._downloaded, target, restart=True)
        if not ok:
            QMessageBox.warning(self, APP_TITLE, msg)
            return
        # 替换脚本在后台跑（会等主程序退出），这里绝对不能删更新包
        self._installing = True
        QMessageBox.information(self, APP_TITLE, msg + '\n\n程序即将关闭并自动重启。')
        if self.on_finish:
            try:
                self.on_finish()
            except Exception:
                pass
        app = QApplication.instance()
        # 给后台替换脚本留出启动时间（PowerShell 冷启动约 0.5 秒），
        # 它会在我们退出后继续轮询，等文件解锁就覆盖。
        QTimer.singleShot(1200, app.quit if app else (lambda: None))
        self.close()

    # ---------------- 其它 ----------------
    def _ignore(self):
        if self.on_finish:
            try:
                self.on_finish(ignore=self.info.tag)
            except TypeError:
                try:
                    self.on_finish()
                except Exception:
                    pass
            except Exception:
                pass
        self.close()

    def closeEvent(self, e):
        # 关掉对话框时把下载停掉，临时文件清掉
        dl = getattr(self, '_dl', None)
        if dl is not None and getattr(dl, '_reply', None) is not None:
            try:
                dl._reply.abort()
            except Exception:
                pass
        # 已经点了「重启并安装」的，更新包要留给后台脚本，不能删
        if self._downloaded and not self._installing:
            try:
                os.remove(self._downloaded)
            except Exception:
                pass
        super().closeEvent(e)
