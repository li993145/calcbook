# -*- coding: utf-8 -*-
"""PyInstaller 打包脚本"""
import PyInstaller.__main__
import os

here = os.path.dirname(os.path.abspath(__file__))
icon = os.path.join(here, 'calcbook.ico')        # 程序图标（猫）：exe + 窗口/标题栏
file_icon = os.path.join(here, 'calcbook_file.ico')  # 工程文件图标（文件样式）：.gcls 关联

args = [
    os.path.join(here, 'main.py'),
    '--name=工程量计算书',
    '--onefile',
    '--windowed',
    '--clean',
    '--noconfirm',
    f'--distpath={os.path.join(here, "dist")}',
    f'--workpath={os.path.join(here, "build")}',
    f'--specpath={os.path.join(here, "build")}',
    f'--add-data={os.path.join(here, "core")}{os.pathsep}core',
    f'--add-data={os.path.join(here, "assets")}{os.pathsep}assets',
    f'--add-data={icon}{os.pathsep}.',
    '--hidden-import=openpyxl',
    '--hidden-import=PyQt5.QtCore',
    '--hidden-import=PyQt5.QtGui',
    '--hidden-import=PyQt5.QtWidgets',
    # V5.2 自动更新要用 QNetworkAccessManager —— 不显式写进来，
    # 打包后的 exe 里 import core.updater 会直接 ImportError
    '--hidden-import=PyQt5.QtNetwork',
]
if os.path.exists(file_icon):
    args.append(f'--add-data={file_icon}{os.pathsep}.')
if os.path.exists(icon):
    args.append(f'--icon={icon}')
PyInstaller.__main__.run(args)
