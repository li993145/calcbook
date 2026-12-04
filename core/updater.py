# -*- coding: utf-8 -*-
"""自动更新：从 Gitee Release 拉取最新版本，下载并就地替换本程序。

设计要点
--------
* **只用公开 API**：Gitee 的 ``/repos/{o}/{r}/releases`` 对公开仓库匿名可读，
  所以客户端不需要（也不应该）把写权限 token 打进 exe 里。
* **纯函数与网络分离**：版本解析、挑最新版、找 exe 附件、解析 SHA256
  都是模块级纯函数，可以脱离 Qt 离线跑测试；网络部分用
  ``QNetworkAccessManager``（异步，不卡界面）。
* **替换运行中的 exe**：Windows 上正在运行的 exe 文件不能被覆盖删除，
  但**允许改名**。所以替换脚本是「先给旧 exe 改名 → 再把新文件移进来 →
  重启」，而不是直接覆盖。
* **保持文件名不变**：新版本附件可能叫 ``工程量计算书V5.2.exe``，但替换时
  一律用目标 exe 的原名落盘，用户原有的快捷方式 / 收藏夹不会失效。
"""

import hashlib
import os
import re
import subprocess
import sys

from PyQt5.QtCore import QObject, QUrl, pyqtSignal

try:
    from PyQt5.QtNetwork import QNetworkAccessManager, QNetworkRequest
    HAS_NET = True
except Exception:          # pragma: no cover - 打包漏了 QtNetwork 时的兜底
    QNetworkAccessManager = None
    QNetworkRequest = None
    HAS_NET = False

NET_ERROR = '这个版本没有打包网络组件，无法在线检查更新（请到发布页手动下载）'

# ------------------------------------------------------------------ 常量
GITEE_REPO = 'li993145/calcbook'
API_RELEASES = ('https://gitee.com/api/v5/repos/%s/releases'
                 '?per_page=20&sort=created&direction=desc') % GITEE_REPO
RELEASE_PAGE = 'https://gitee.com/%s/releases' % GITEE_REPO

USER_AGENT = 'CalcBook-Updater/1.0'
DEFAULT_TIMEOUT_MS = 15000


def repo_api(repo=GITEE_REPO):
    """返回该仓库的 releases 列表 API（匿名可读）。"""
    return ('https://gitee.com/api/v5/repos/%s/releases'
            '?per_page=20&sort=created&direction=desc') % repo


# ------------------------------------------------------------------ 版本
_VER_RE = re.compile(r'(\d+(?:\.\d+)*)')


def parse_version(text):
    """``'v5.1'`` / ``'5.1.2'`` / ``'工程量计算书 V5.1'`` → ``(5, 1)``。

    解析不出来返回空元组（调用方按“没有版本信息”处理）。
    """
    if text is None:
        return ()
    m = _VER_RE.search(str(text))
    if not m:
        return ()
    return tuple(int(x) for x in m.group(1).split('.'))


def version_text(ver):
    """``(5, 1)`` → ``'5.1'``。"""
    return '.'.join(str(x) for x in (ver or ()))


def _version_key(ver):
    """把版本元组补齐成可比较的定长元组：``(5,1)`` → ``(5,1,0)``。"""
    t = tuple(ver or ())
    if not t:
        return ()
    return t + (0,) * (4 - len(t))


def select_newer_release(releases, current_ver, allow_prerelease=False):
    """从 releases 列表里挑出**版本号比当前高**的最新一个。

    ``releases`` 是 Gitee 返回的 dict 列表。挑不到返回 ``None``。

    注意：不能直接用列表第一个（那是按创建时间排的），必须按 tag 里的
    版本号比较，否则会出现「发了 v5.2 又补发了 v5.1.1，结果提示降级」。
    """
    cur = parse_version(current_ver)
    if not cur:
        cur = ()
    best = None
    for rel in (releases or []):
        if not isinstance(rel, dict):
            continue
        if rel.get('prerelease') and not allow_prerelease:
            continue
        ver = parse_version(rel.get('tag_name') or rel.get('name'))
        if not ver:
            continue
        if cur and _version_key(ver) <= _version_key(cur):
            continue
        if best is None or _version_key(ver) > _version_key(best[0]):
            best = (ver, rel)
    return best[1] if best else None


def find_exe_asset(release):
    """在 release 的 assets 里挑出 exe 附件。

    Gitee 会自动附带源码 zip / tar.gz，所以不能取第一个，得按扩展名找。
    找不到返回 ``None``。
    """
    for a in ((release or {}).get('assets') or []):
        if not isinstance(a, dict):
            continue
        name = str(a.get('name') or '')
        url = str(a.get('browser_download_url') or '')
        if url and name.lower().endswith('.exe'):
            return a
    return None


_SHA_RE = re.compile(r'sha256[\s:：=]*`?([0-9a-fA-F]{64})`?', re.I)


def extract_sha256(body):
    """从 Release 正文里抠出 SHA256（发布脚本会写进去），没有返回 ``''``。"""
    m = _SHA_RE.search(body or '')
    return m.group(1).lower() if m else ''


def sha256_file(path, chunk=1 << 20):
    """算文件 SHA256（小写十六进制）。"""
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        while True:
            b = f.read(chunk)
            if not b:
                break
            h.update(b)
    return h.hexdigest()


def is_frozen():
    """是否跑在 PyInstaller 打包出来的 exe 里。"""
    return bool(getattr(sys, 'frozen', False))


def current_exe_path():
    """当前正在运行的可执行文件路径；源码运行返回空串。"""
    if not is_frozen():
        return ''
    return os.path.abspath(sys.executable)


# ------------------------------------------------------------------ 更新信息
class UpdateInfo(object):
    """一次「检查到新版本」的结果。"""

    def __init__(self, tag='', version=(), url='', notes='', sha256='',
                 page='', name=''):
        self.tag = tag or ''
        self.version = tuple(version or ())
        self.url = url or ''
        self.notes = notes or ''
        self.sha256 = (sha256 or '').lower()
        self.page = page or ''
        self.name = name or ''

    @property
    def version_text(self):
        return version_text(self.version)

    def __repr__(self):
        return '<UpdateInfo v%s %s>' % (self.version_text, self.tag)


def info_from_release(rel, repo=GITEE_REPO):
    """把 Gitee 的 release dict 转成 ``UpdateInfo``；没有 exe 附件返回 ``None``。"""
    if not rel:
        return None
    asset = find_exe_asset(rel)
    if not asset:
        return None
    tag = str(rel.get('tag_name') or '')
    ver = parse_version(tag or rel.get('name'))
    body = str(rel.get('body') or '')
    return UpdateInfo(
        tag=tag,
        version=ver,
        url=str(asset.get('browser_download_url') or ''),
        notes=body,
        sha256=extract_sha256(body),
        page='https://gitee.com/%s/releases/tag/%s' % (repo, tag),
        name=str(asset.get('name') or ''),
    )


def clean_notes(body, limit=1600):
    """把 Release 正文整理成适合在弹窗里显示的纯文本片段。"""
    text = str(body or '')
    # 去掉 markdown 标题符号、引用符号、代码围栏
    text = re.sub(r'```.*?```', '', text, flags=re.S)
    lines = []
    for ln in text.splitlines():
        ln = ln.strip()
        if not ln:
            continue
        ln = re.sub(r'^#{1,6}\s*', '', ln)
        ln = re.sub(r'^>\s*', '', ln)
        ln = re.sub(r'^\*\*|\*\*$', '', ln)
        ln = ln.replace('`', '')
        ln = re.sub(r'^\s*[-*+]\s+', '· ', ln)
        lines.append(ln)
    out = '\n'.join(lines)
    if len(out) > limit:
        out = out[:limit].rstrip() + '\n…'
    return out


# ------------------------------------------------------------------ 网络
def _make_request(url):
    req = QNetworkRequest(QUrl(url))
    req.setRawHeader(b'User-Agent', USER_AGENT.encode('ascii'))
    try:
        # Qt 5.15 起枚举名变了；两处都设一下，兼容老版本
        req.setAttribute(QNetworkRequest.FollowRedirectsAttribute, True)
    except Exception:
        pass
    try:
        req.setAttribute(QNetworkRequest.RedirectPolicyAttribute,
                         QNetworkRequest.NoLessSafeRedirectPolicy)
    except Exception:
        pass
    return req


class UpdateChecker(QObject):
    """异步查询 Gitee 上的最新版本。

    信号：
      * ``checked(UpdateInfo)``  —— 发现了新版本
      * ``no_update()``          —— 已是最新
      * ``failed(str)``          —— 网络 / 解析失败
    """

    checked = pyqtSignal(object)
    no_update = pyqtSignal()
    failed = pyqtSignal(str)

    def __init__(self, current_ver='', repo=GITEE_REPO, parent=None):
        super().__init__(parent)
        self.current_ver = current_ver
        self.repo = repo
        self._nam = QNetworkAccessManager(self)
        self._reply = None

    def check(self):
        if not HAS_NET:
            self.failed.emit(NET_ERROR)
            return None
        url = repo_api(self.repo)
        self._reply = self._nam.get(_make_request(url))
        self._reply.finished.connect(self._on_finished)
        return self._reply

    def _on_finished(self):
        reply = self._reply
        self._reply = None
        if reply is None:
            return
        try:
            if reply.error() != reply.NoError:
                self.failed.emit('网络请求失败：%s' % (reply.errorString() or '未知错误'))
                return
            raw = bytes(reply.readAll().data())
            import json
            data = json.loads(raw.decode('utf-8', 'replace'))
        except Exception as e:
            self.failed.emit('无法解析更新信息：%s' % e)
            return
        finally:
            reply.deleteLater()

        if isinstance(data, dict):
            data = [data]
        rel = select_newer_release(data, self.current_ver)
        if not rel:
            self.no_update.emit()
            return
        info = info_from_release(rel, self.repo)
        if not info:
            self.failed.emit('新版本里没有找到 exe 安装包')
            return
        self.checked.emit(info)


class Downloader(QObject):
    """异步下载更新包。

    信号：
      * ``progress(int, int)``  —— 已收字节 / 总字节（总字节 0 表示未知）
      * ``finished(str)``       —— 本地文件路径
      * ``failed(str)``
    """

    progress = pyqtSignal(int, int)
    finished = pyqtSignal(str)
    failed = pyqtSignal(str)

    def __init__(self, url, dest, parent=None):
        super().__init__(parent)
        self.url = url
        self.dest = dest
        self._nam = QNetworkAccessManager(self)
        self._reply = None
        self._f = None
        self._got = 0
        self._total = 0

    def start(self):
        if not HAS_NET:
            self.failed.emit(NET_ERROR)
            return None
        try:
            self._f = open(self.dest, 'wb')
        except Exception as e:
            self.failed.emit('无法写入临时文件：%s' % e)
            return None
        self._reply = self._nam.get(_make_request(self.url))
        self._reply.downloadProgress.connect(self._on_progress)
        self._reply.readyRead.connect(self._on_ready)
        self._reply.finished.connect(self._on_finished)
        return self._reply

    def _on_progress(self, received, total):
        self._got = received
        self._total = total
        self.progress.emit(received, total)

    def _on_ready(self):
        if self._reply is None or self._f is None:
            return
        try:
            self._f.write(bytes(self._reply.readAll().data()))
        except Exception:
            pass

    def _on_finished(self):
        reply = self._reply
        self._reply = None
        if reply is None:
            return
        err = reply.error()
        errtext = reply.errorString() or ''
        try:
            if self._f is not None:
                try:
                    self._f.write(bytes(reply.readAll().data()))
                except Exception:
                    pass
                self._f.close()
        finally:
            self._f = None
        reply.deleteLater()
        if err != reply.NoError:
            self.failed.emit('下载失败：%s' % errtext)
            return
        try:
            if os.path.getsize(self.dest) <= 0:
                raise IOError('文件为空')
        except Exception as e:
            self.failed.emit('下载内容无效：%s' % e)
            return
        self.finished.emit(self.dest)


# ------------------------------------------------------------------ 替换
def build_replace_script(new_exe, target_exe, restart=True, log_path=''):
    """生成「等主程序退出 → 覆盖替换 → 重启」的 PowerShell 脚本。

    **为什么必须等主程序退出**：实测（probe_v52c）Windows 上运行中的 exe
    虽然*允许改名*，但**原路径仍被占用**，新文件根本放不进去 → 所以
    「先改名再移入」这条路是走不通的。唯一可靠的做法是外部脚本轮询，
    等进程真正退出后再覆盖。

    **为什么用 PowerShell 不用 cmd**：
      * 中文路径写在 UTF-8 BOM 的 .ps1 里不会乱码（cmd 脚本要看系统代码页，
        936 / 437 表现不一致）；
      * ``Copy-Item -Force`` 的覆盖语义比 cmd 的 move 稳；
      * ``Start-Process`` 重新拉起更干净。

    ``log_path`` 只给排查用（测试时看脚本跑到哪一步），生产不传。

    返回 ``(脚本内容, 脚本文件路径)``；非 Windows 返回 ``(None, None)``。
    """
    if os.name != 'nt':
        return None, None
    new_exe = os.path.abspath(new_exe).replace('"', '""')
    target_exe = os.path.abspath(target_exe).replace('"', '""')
    ps = [
        '$ErrorActionPreference = "SilentlyContinue"',
    ]
    if log_path:
        ps.append('$log = "%s"' % os.path.abspath(log_path).replace('"', '""'))
        ps.append('function L($m) { Add-Content -LiteralPath $log -Value $m }')
        ps.append('L "started"')
    ps += [
        '$new = "%s"' % new_exe,
        '$tgt = "%s"' % target_exe,
        # 最多轮询 90 次 × 0.8 秒 ≈ 72 秒
        'for ($i = 0; $i -lt 90; $i++) {',
        '  Start-Sleep -Milliseconds 800',
        '  if (-not (Test-Path -LiteralPath $new)) {',
    ]
    if log_path:
        ps.append('    L "new file gone at $i"')
    ps.append('    break')
    ps += [
        '  }',
        '  try {',
        '    Copy-Item -LiteralPath $new -Destination $tgt -Force -ErrorAction Stop',
        '    Remove-Item -LiteralPath $new -Force -ErrorAction SilentlyContinue',
        '    Remove-Item -LiteralPath ($tgt + ".old") -Force -ErrorAction SilentlyContinue',
    ]
    if log_path:
        ps.append('    L "copy ok at $i"')
    if restart:
        ps.append('    Start-Process -FilePath $tgt')
    ps += [
        '    exit 0',
        '  } catch {',
    ]
    if log_path:
        ps.append('    L "copy failed at $i"')
    ps += [
        '  }',
        '}',
    ]
    if log_path:
        ps.append('L "gave up"')
    ps.append('exit 1')
    content = '\n'.join(ps)
    import tempfile
    fd, path = tempfile.mkstemp(prefix='calcbook_update_', suffix='.ps1')
    # UTF-8 with BOM：PowerShell 5.1 只有带 BOM 才按 UTF-8 解析，中文路径才不会乱
    with os.fdopen(fd, 'w', encoding='utf-8-sig') as f:
        f.write(content)
    return content, path


def apply_update(new_exe, target_exe, restart=True):
    """执行替换：返回 ``(True, 说明)`` 或 ``(False, 失败原因)``。

    Windows 下会拉起一个脱离本进程的 PowerShell 脚本，等主程序退出后
    覆盖替换并重启。
    """
    new_exe = os.path.abspath(new_exe)
    target_exe = os.path.abspath(target_exe)
    if not os.path.isfile(new_exe):
        return False, '更新包不存在：%s' % new_exe
    if not os.path.isfile(target_exe):
        return False, '找不到当前程序文件：%s' % target_exe

    if os.name != 'nt':
        import shutil
        try:
            shutil.move(new_exe, target_exe)
        except Exception as e:
            return False, '替换失败：%s' % e
        if restart:
            try:
                subprocess.Popen([target_exe])
            except Exception:
                pass
        return True, '已替换（请重新启动程序）'

    script, path = build_replace_script(new_exe, target_exe, restart)
    if not path:
        return False, '无法生成替换脚本'
    # ⚠ **绝对不能用 DETACHED_PROCESS**：实测（probe_v52c）带上它启动的
    #   PowerShell 脚本**根本不执行**（没有 console 时 PowerShell 初始化失败），
    #   替换会永远不生效。用 CREATE_NEW_PROCESS_GROUP | CREATE_NO_WINDOW
    #   —— 同样能让脚本脱离主程序生命周期，且不弹黑窗。
    flags = 0
    for name in ('CREATE_NEW_PROCESS_GROUP', 'CREATE_NO_WINDOW'):
        flags |= getattr(subprocess, name, 0)
    try:
        subprocess.Popen(
            ['powershell.exe', '-NoProfile', '-NonInteractive',
             '-ExecutionPolicy', 'Bypass', '-File', path],
            creationflags=flags, close_fds=True)
    except Exception as e:
        return False, '无法启动替换进程：%s' % e
    return True, '更新已就绪，程序将在退出后自动替换并重启'
