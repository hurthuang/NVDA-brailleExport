# -*- coding: utf-8 -*-
# brailleExport — NVDA Global Plugin
# 攔截 NVDA 點字輸出並匯出為檔案

import globalPluginHandler
import braille
import ui
import wx
import os
import datetime
import scriptHandler
from scriptHandler import script
import addonHandler
import gui
import config
import logHandler
import api  # 引入 NVDA 的 api 模組以使用剪貼簿功能
import threading
import urllib.request
import json
import re
import tempfile
import textInfos

addonHandler.initTranslation()
log = logHandler.log

# ──────────────────────────────────────────────
# 檢查更新
# ──────────────────────────────────────────────
GITHUB_LATEST_API = "https://api.github.com/repos/hurthuang/NVDA-brailleExport/releases/latest"

def _parse_version(v):
    nums = [int(p) for p in re.findall(r'\d+', v)]
    nums += [0] * (4 - len(nums))
    return tuple(nums[:4])

def _current_version():
    try:
        return addonHandler.getCodeAddon().manifest.get("version", "0")
    except Exception:
        return "0"

def _from_store():
    """從 NVDA 附加元件商店安裝的，NVDA 會在 addons 資料夾放「<名稱>.json」；這時更新交給商店，不自己查 GitHub。"""
    try:
        return os.path.isfile(addonHandler.getCodeAddon().path + ".json")
    except Exception:
        return False

def _check_update_worker(silent=False):
    """silent=True 用於開機自動檢查：沒有新版本時完全不提示，避免每次啟動都念一次。"""
    if _from_store():
        if not silent:
            wx.CallAfter(ui.message, "這個附加元件是從 NVDA 附加元件商店安裝的，請到附加元件商店更新。")
        return
    current = _current_version()
    req = urllib.request.Request(
        GITHUB_LATEST_API,
        headers={"User-Agent": "brailleExport-update-check", "Accept": "application/vnd.github+json"},
    )
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except Exception as e:
        if not silent:
            wx.CallAfter(ui.message, f"檢查更新失敗：{e}")
        return

    latest = data.get("tag_name", "").lstrip("vV")
    if _parse_version(latest) <= _parse_version(current):
        if not silent:
            wx.CallAfter(ui.message, f"目前已是最新版本（v{current}）。")
        return

    asset_url = None
    for asset in data.get("assets", []):
        if asset.get("name", "").endswith(".nvda-addon"):
            asset_url = asset.get("browser_download_url")
            break
    release_url = data.get("html_url", "https://github.com/hurthuang/NVDA-brailleExport/releases")
    wx.CallAfter(_prompt_update, latest, current, asset_url, release_url)

def _prompt_update(latest, current, asset_url, release_url):
    """在主執行緒彈出確認對話框；使用者按是才下載並開啟安裝。"""
    if not asset_url:
        ui.browseableMessage(
            f"有新版本可更新：v{latest}（目前使用：v{current}）\n\n下載頁面：\n{release_url}",
            "brailleExport 有新版本",
        )
        return
    result = gui.messageBox(
        f"發現新版本 v{latest}（目前使用：v{current}）。\n\n是否立即下載並安裝？",
        "brailleExport 有新版本",
        wx.YES_NO | wx.ICON_QUESTION,
    )
    if result == wx.YES:
        ui.message("正在下載更新…")
        threading.Thread(target=_download_and_install_worker, args=(asset_url,), daemon=True).start()

def _download_and_install_worker(asset_url):
    req = urllib.request.Request(asset_url, headers={"User-Agent": "brailleExport-update-check"})
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            content = resp.read()
    except Exception as e:
        wx.CallAfter(ui.message, f"下載更新失敗：{e}")
        return

    tmp_path = os.path.join(tempfile.gettempdir(), "brailleExport-update.nvda-addon")
    try:
        with open(tmp_path, "wb") as f:
            f.write(content)
    except Exception as e:
        wx.CallAfter(ui.message, f"儲存更新檔失敗：{e}")
        return

    # 交給系統開啟，觸發 NVDA 原生的附加元件安裝確認流程
    wx.CallAfter(os.startfile, tmp_path)

# ──────────────────────────────────────────────
# Cell 轉換
# ──────────────────────────────────────────────
BRAILLE_UNICODE_BASE = 0x2800

def cells_to_unicode(cells):
    """NVDA cells → Unicode 點字字串（保留完整的 8 點資訊）"""
    return "".join(chr(BRAILLE_UNICODE_BASE | (c & 0xFF)) for c in cells)

# NABCC (North American Braille Computer Code) lookup table
_NABCC = {
    0x01: 'a', 0x02: '1', 0x03: 'b', 0x04: "'", 0x05: 'k',
    0x06: '2', 0x07: 'l', 0x08: '`', 0x09: 'c', 0x0A: 'i', 0x0B: 'f',
    0x0C: '/', 0x0D: 'm', 0x0E: 's', 0x0F: 'p', 0x10: '"', 0x11: 'e',
    0x12: '3', 0x13: 'h', 0x14: '9', 0x15: 'o', 0x16: '6', 0x17: 'r',
    0x18: '^', 0x19: 'd', 0x1A: 'j', 0x1B: 'g', 0x1C: '>', 0x1D: 'n',
    0x1E: 't', 0x1F: 'q', 0x20: ',', 0x21: '*', 0x22: '5', 0x23: '<',
    0x24: '-', 0x25: 'u', 0x26: '8', 0x27: 'v', 0x28: '.', 0x29: '%',
    0x2A: '[', 0x2B: '$', 0x2C: '+', 0x2D: 'x', 0x2E: '!', 0x2F: '&',
    0x30: ';', 0x31: ':', 0x32: '4', 0x33: '\\', 0x34: '0', 0x35: 'z',
    0x36: '7', 0x37: '(', 0x38: '_', 0x39: '?', 0x3A: 'w', 0x3B: ']',
    0x3C: '#', 0x3D: 'y', 0x3E: ')', 0x3F: '=',
}

def cells_to_brf(cells):
    """NVDA cells → BRF ASCII (BRF 本身為 6 點標準)"""
    parts = []
    for c in cells:
        bits = c & 0x3F
        if bits == 0:
            parts.append(' ')   
        else:
            parts.append(_NABCC.get(bits, '?'))
    return ''.join(parts).rstrip(' ')

def _default_export_dir():
    return os.path.join(os.path.expanduser("~"), "Desktop")

# ──────────────────────────────────────────────
# 設定存取
# ──────────────────────────────────────────────
CONFIG_SECTION = "brailleExport"
CONFIG_DEFAULTS = {
    "exportDir": _default_export_dir(),
    "exportFormat": "unicode",
    "exportDestination": "clipboard",  # 已將預設修改為剪貼簿 (clipboard)
    "addTimestamp": "True",
    "cellsPerLine": "40",
}

def _cfg():
    if CONFIG_SECTION not in config.conf:
        config.conf[CONFIG_SECTION] = {}
    sec = config.conf[CONFIG_SECTION]
    for k, v in CONFIG_DEFAULTS.items():
        if k not in sec:
            sec[k] = v
    return sec

def _cfg_bool(key):
    return str(_cfg().get(key, CONFIG_DEFAULTS[key])).lower() in ("true", "1", "yes")

def _cfg_int(key):
    try:
        return int(_cfg().get(key, CONFIG_DEFAULTS[key]))
    except (ValueError, TypeError):
        return int(CONFIG_DEFAULTS[key])

def _cfg_str(key):
    return str(_cfg().get(key, CONFIG_DEFAULTS[key]))


# ══════════════════════════════════════════════
# 主外掛類別
# ══════════════════════════════════════════════
class GlobalPlugin(globalPluginHandler.GlobalPlugin):

    scriptCategory = "點字輸出匯出"

    def __init__(self):
        super().__init__()
        self._recording = False
        self._buffer = []        
        self._origUpdate = None
        self._hooked = False
        # 移動追蹤：使用者移到下一個項目時，就算點字跟上一幀一樣也要記錄
        self._origMoveMethods = {}
        self._moved = False
        self._forceNext = False
        self._lastKey = None
        self._hookBraille()
        self._buildMenu()
        log.info("[brailleExport] loaded OK (Default: Clipboard)")
        # 啟動時背景自動檢查一次更新，延遲幾秒避免搶在 NVDA 啟動流程前面；有新版才提示，沒有則靜默
        wx.CallLater(5000, lambda: threading.Thread(
            target=_check_update_worker, kwargs={"silent": True}, daemon=True
        ).start())

    def _hookBraille(self):
        try:
            handler = braille.handler
            if handler is None:
                return
            
            if hasattr(handler, "_writeCells") and not getattr(handler, "_beExportHooked", False):
                self._origWriteCells = handler._writeCells
                handler._writeCells = self._hookedWriteCells
                handler._beExportHooked = True
                self._hookType = "writeCells"
                self._hooked = True
            elif hasattr(handler, "update") and not getattr(handler, "_beExportHooked", False):
                self._origUpdate = handler.update
                handler.update = self._hookedUpdate
                handler._beExportHooked = True
                self._hookType = "update"
                self._hooked = True
            if self._hooked:
                self._hookMoveMethods(handler)
        except Exception as e:
            log.error(f"[brailleExport] hookBraille error: {e}")

    # 代表「使用者移動了位置」的點字處理器方法。游標閃爍不會經過這些方法。
    _MOVE_METHODS = (
        "handleCaretMove", "handleReviewMove", "handleGainFocus",
        "scrollForward", "scrollBack", "routeTo",
    )

    def _hookMoveMethods(self, handler):
        for name in self._MOVE_METHODS:
            orig = getattr(handler, name, None)
            if orig is None or name in self._origMoveMethods:
                continue
            self._origMoveMethods[name] = orig
            setattr(handler, name, self._makeMoveWrapper(orig))
        # _writeCells 模式下另外包 update：移動後的第一次重畫才強制記錄
        if self._hookType == "writeCells" and self._origUpdate is None and hasattr(handler, "update"):
            self._origUpdate = handler.update
            handler.update = self._markedUpdate

    def _makeMoveWrapper(self, orig):
        def wrapper(*args, **kwargs):
            if self._recording:
                self._moved = True
            return orig(*args, **kwargs)
        return wrapper

    @staticmethod
    def _positionKey():
        """游標（瀏覽模式的游標，或檢閱游標）所在那一行的位置；取不到時傳回 None。"""
        try:
            try:
                info = api.getCaretPosition()
            except Exception:
                info = api.getReviewPosition()
            info = info.copy()
            info.expand(textInfos.UNIT_LINE)
            return (id(info.obj), info.bookmark)
        except Exception:
            return None

    def _takeMove(self):
        """有移動、而且游標換到別行（或取不到位置）時傳回 True。
        在最後一行再按往下鍵，NVDA 也會通知游標移動，但位置沒變，不該再記一次。"""
        if not self._moved:
            return False
        self._moved = False
        key = self._positionKey()
        if key is not None and key == self._lastKey:
            return False
        self._lastKey = key
        return True

    def _markedUpdate(self, *args, **kwargs):
        if self._takeMove():
            self._forceNext = True
        try:
            return self._origUpdate(*args, **kwargs)
        finally:
            self._forceNext = False

    def _ensureHook(self):
        if not self._hooked:
            self._hookBraille()

    def _process_new_frame(self, cl, force=False):
        if not self._buffer:
            self._buffer.append(cl)
            return

        # 移動後的第一次重畫：相鄰兩項點字相同（例如兩個一樣的算式）也要各記一次
        if force:
            self._buffer.append(cl)
            return

        prev = self._buffer[-1]
        if cl == prev:
            return

        if len(cl) == len(prev):
            diffs = [(i, cl[i], prev[i]) for i in range(len(cl)) if cl[i] != prev[i]]
            if len(diffs) == 1:
                i, c_new, c_old = diffs[0]
                if (c_new & 0x3F) == (c_old & 0x3F):
                    if bin(c_new).count('1') < bin(c_old).count('1'):
                        self._buffer[-1] = cl  
                    return 
        
        self._buffer.append(cl)

    def _hookedWriteCells(self, cells):
        if self._recording and cells:
            force = self._forceNext
            self._forceNext = False
            self._process_new_frame(self._cellsWithoutCursor(cells), force=force)
        self._origWriteCells(cells)

    @staticmethod
    def _cellsWithoutCursor(cells):
        """寫到顯示器的點字含游標（游標點會隨閃爍變化）；改用點字緩衝區本身的內容，裡面沒有游標。
        不用把第 7、8 點全部濾掉，8 點點字的內容不受影響。"""
        cl = list(cells)
        try:
            base = list(braille.handler.buffer.windowBrailleCells)
            if base and len(base) <= len(cl):
                return base + [0] * (len(cl) - len(base))
        except Exception:
            pass
        return cl

    def _hookedUpdate(self, *args, **kwargs):
        force = self._takeMove()
        self._origUpdate(*args, **kwargs)
        if self._recording:
            try:
                cl = list(braille.handler.buffer.windowBrailleCells)
                if cl:
                    self._process_new_frame(cl, force=force)
            except Exception:
                pass

    def _unhookBraille(self):
        try:
            handler = braille.handler
            if handler is None:
                return
            if getattr(handler, "_beExportHooked", False):
                if hasattr(self, "_origWriteCells") and self._origWriteCells:
                    handler._writeCells = self._origWriteCells
                    self._origWriteCells = None
                if self._origUpdate:
                    handler.update = self._origUpdate
                    self._origUpdate = None
                for name, orig in self._origMoveMethods.items():
                    setattr(handler, name, orig)
                self._origMoveMethods.clear()
                handler._beExportHooked = False
            self._hooked = False
        except Exception as e:
            pass

    def _buildMenu(self):
        try:
            self._menu = wx.Menu()
            item = self._menu.Append(wx.ID_ANY, "立即匯出目前畫面(&E)")
            gui.mainFrame.sysTrayIcon.Bind(wx.EVT_MENU, self._onExportCurrent, item)
            item = self._menu.Append(wx.ID_ANY, "開始錄製(&R)")
            gui.mainFrame.sysTrayIcon.Bind(wx.EVT_MENU, self._onStartRecord, item)
            item = self._menu.Append(wx.ID_ANY, "停止錄製並匯出(&S)")
            gui.mainFrame.sysTrayIcon.Bind(wx.EVT_MENU, self._onStopExport, item)
            self._menu.AppendSeparator()
            item = self._menu.Append(wx.ID_ANY, "設定(&O)…")
            gui.mainFrame.sysTrayIcon.Bind(wx.EVT_MENU, self._onSettings, item)
            self._mainMenuItem = gui.mainFrame.sysTrayIcon.menu.AppendSubMenu(
                self._menu, "點字匯出(&X)"
            )
        except Exception as e:
            log.error(f"[brailleExport] buildMenu error: {e}")

    @script(description="立即匯出目前點字顯示畫面快照", gesture="kb:NVDA+shift+c")
    def script_exportCurrent(self, gesture):
        self._exportCurrentCells()

    @script(description="開始錄製點字輸出（再按一次停止並匯出）", gesture="kb:NVDA+shift+r")
    def script_toggleRecord(self, gesture):
        if self._recording:
            self._stopRecordAndExport()
        else:
            self._startRecord()

    @script(description="開啟點字匯出設定對話框")
    def script_openSettings(self, gesture):
        wx.CallAfter(self._openSettingsDlg)

    def _onExportCurrent(self, evt):
        wx.CallAfter(self._exportCurrentCells)

    def _onStartRecord(self, evt):
        wx.CallAfter(self._startRecord)

    def _onStopExport(self, evt):
        wx.CallAfter(self._stopRecordAndExport)

    def _onSettings(self, evt):
        wx.CallAfter(self._openSettingsDlg)

    def _openSettingsDlg(self):
        gui.mainFrame.prePopup()
        dlg = BrailleExportSettingsDialog(gui.mainFrame)
        dlg.ShowModal()
        dlg.Destroy()
        gui.mainFrame.postPopup()

    def _exportCurrentCells(self):
        self._ensureHook()
        try:
            handler = braille.handler
            if handler is None:
                ui.message("目前沒有點字處理器。")
                return
            cells = list(handler.buffer.windowBrailleCells)
            
            try:
                buf = handler.buffer
                if hasattr(buf, 'cursorPos') and hasattr(buf, 'windowPos'):
                    if buf.cursorPos is not None and buf.windowPos is not None:
                        cursor_idx = buf.cursorPos - buf.windowPos
                        if 0 <= cursor_idx < len(cells):
                            cells[cursor_idx] &= 0x3F
            except Exception:
                pass
                
            if not any(c != 0 for c in cells):
                ui.message("目前點字顯示器為空白。")
                return
                
            text = self._generateText([cells])
            dest = _cfg_str("exportDestination")
            
            if dest == "clipboard":
                if api.copyToClip(text.strip()):
                    ui.message("快照已複製到剪貼簿。")
                else:
                    ui.message("複製到剪貼簿失敗。")
            else:
                path = self._buildPath("snapshot")
                self._writeFile(path, text)
                ui.message(f"已匯出：{path}")
                
        except Exception as e:
            ui.message(f"處理失敗：{e}")

    def _startRecord(self):
        self._ensureHook()
        if self._recording:
            ui.message("錄製已在進行中。")
            return
        self._buffer.clear()
        ui.message("開始錄製點字輸出。再次執行指令停止並匯出。")
        wx.CallLater(400, self._beginRecordingNow)

    def _beginRecordingNow(self):
        self._buffer.clear()
        self._moved = False
        self._forceNext = False
        self._lastKey = self._positionKey()
        # 先記下目前顯示的內容（主畫面，不是「開始錄製」那則訊息）。
        # 不然第一項要等畫面有變化才會記到，使用者直接往下移時第一項就漏掉了。
        try:
            cl = list(braille.handler.mainBuffer.windowBrailleCells)
            if any(cl):
                self._buffer.append(cl)
        except Exception:
            pass
        self._recording = True
        log.info("[brailleExport] recording started")

    def _stopRecordAndExport(self):
        if not self._recording:
            ui.message("目前沒有進行錄製。")
            return
        self._recording = False
        if not self._buffer:
            ui.message("緩衝區為空，未產生內容。")
            return
            
        n = len(self._buffer)
        text = self._generateText(self._buffer)
        self._buffer.clear()
        
        dest = _cfg_str("exportDestination")
        if dest == "clipboard":
            if api.copyToClip(text.strip()):
                ui.message(f"錄製完成，共 {n} 幀，已複製到剪貼簿。")
            else:
                ui.message("複製到剪貼簿失敗。")
        else:
            path = self._buildPath("record")
            self._writeFile(path, text)
            ui.message(f"錄製完成，共 {n} 幀，已匯出：{path}")

    # ──────────────────────────────────────────
    # 產生文字與檔案
    # ──────────────────────────────────────────
    def _generateText(self, frames):
        """將紀錄的 frames 轉換為完整的格式化文字"""
        fmt = _cfg_str("exportFormat")
        cells_per_line = _cfg_int("cellsPerLine")
        lines = []
        for frame in frames:
            raw = cells_to_unicode(frame) if fmt == "unicode" else cells_to_brf(frame)
            for i in range(0, max(len(raw), 1), cells_per_line):
                # \u884c\u5c3e\u7684\u7a7a\u767d\u65b9\uff08\u986f\u793a\u5668\u6c92\u7528\u5230\u7684\u683c\u5b50\uff09\u53bb\u6389
                chunk = raw[i:i + cells_per_line].rstrip("\u2800 ")
                if chunk:
                    lines.append(chunk)
        return "\n".join(lines) + "\n"

    def _buildPath(self, prefix):
        export_dir = _cfg_str("exportDir")
        fmt = _cfg_str("exportFormat")
        add_ts = _cfg_bool("addTimestamp")
        ts = f"_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}" if add_ts else ""
        ext = ".txt" if fmt == "unicode" else ".brf"
        os.makedirs(export_dir, exist_ok=True)
        return os.path.join(export_dir, f"braille_{prefix}{ts}{ext}")

    def _writeFile(self, path, content):
        """將文字寫入實體檔案"""
        fmt = _cfg_str("exportFormat")
        enc = "utf-8" if fmt == "unicode" else "ascii"
        with open(path, "w", encoding=enc, newline="\r\n") as f:
            f.write(content)
        log.info(f"[brailleExport] written to {path}")

    def terminate(self):
        self._recording = False
        self._unhookBraille()
        try:
            gui.mainFrame.sysTrayIcon.menu.Remove(self._mainMenuItem)
        except Exception:
            pass
        super().terminate()


# ══════════════════════════════════════════════
# 設定對話框
# ══════════════════════════════════════════════
class BrailleExportSettingsDialog(wx.Dialog):

    def __init__(self, parent):
        super().__init__(parent, title="點字輸出匯出 — 設定")
        sizer = wx.BoxSizer(wx.VERTICAL)

        # ── 輸出目標 ──
        destBox = wx.StaticBox(self, label="輸出目標")
        destSizer = wx.StaticBoxSizer(destBox, wx.HORIZONTAL)
        dest = _cfg_str("exportDestination")
        self._radioFile = wx.RadioButton(self, label="儲存成檔案", style=wx.RB_GROUP)
        self._radioClipboard = wx.RadioButton(self, label="複製到剪貼簿")
        self._radioFile.SetValue(dest != "clipboard")
        self._radioClipboard.SetValue(dest == "clipboard")
        destSizer.Add(self._radioFile, 0, wx.ALL, 4)
        destSizer.Add(self._radioClipboard, 0, wx.ALL, 4)
        sizer.Add(destSizer, 0, wx.EXPAND | wx.ALL, 8)

        # ── 匯出目錄 ──
        dirBox = wx.StaticBox(self, label="匯出目錄 (僅存成檔案時有效)")
        dirSizer = wx.StaticBoxSizer(dirBox, wx.HORIZONTAL)
        self._dirCtrl = wx.TextCtrl(self, value=_cfg_str("exportDir"), size=(320, -1))
        browseBtn = wx.Button(self, label="瀏覽(&B)…")
        browseBtn.Bind(wx.EVT_BUTTON, self._onBrowse)
        dirSizer.Add(self._dirCtrl, 1, wx.EXPAND | wx.ALL, 4)
        dirSizer.Add(browseBtn, 0, wx.ALL, 4)
        sizer.Add(dirSizer, 0, wx.EXPAND | wx.ALL, 8)

        # ── 格式 ──
        fmtBox = wx.StaticBox(self, label="文字格式")
        fmtSizer = wx.StaticBoxSizer(fmtBox, wx.VERTICAL)
        fmt = _cfg_str("exportFormat")
        self._radioUnicode = wx.RadioButton(self, label="Unicode 點字文字  ⠃⠗⠁⠊⠇⠇⠑", style=wx.RB_GROUP)
        self._radioBrf = wx.RadioButton(self, label="BRF ASCII 點字  可送點字印表機")
        self._radioUnicode.SetValue(fmt == "unicode")
        self._radioBrf.SetValue(fmt == "brf")
        fmtSizer.Add(self._radioUnicode, 0, wx.ALL, 4)
        fmtSizer.Add(self._radioBrf, 0, wx.ALL, 4)
        sizer.Add(fmtSizer, 0, wx.EXPAND | wx.ALL, 8)

        # ── 時間戳記 ──
        self._tsCheck = wx.CheckBox(self, label="檔名加入時間戳記(&T)")
        self._tsCheck.SetValue(_cfg_bool("addTimestamp"))
        sizer.Add(self._tsCheck, 0, wx.ALL, 8)

        # ── 每行格數 ──
        rowSizer = wx.BoxSizer(wx.HORIZONTAL)
        rowSizer.Add(wx.StaticText(self, label="每行方數(&C)："), 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, 6)
        self._cellsSpin = wx.SpinCtrl(self, min=10, max=200, initial=_cfg_int("cellsPerLine"))
        rowSizer.Add(self._cellsSpin, 0)
        sizer.Add(rowSizer, 0, wx.ALL, 8)

        btnSizer = wx.StdDialogButtonSizer()
        okBtn = wx.Button(self, wx.ID_OK, "確定")
        okBtn.Bind(wx.EVT_BUTTON, self._onOk)
        cancelBtn = wx.Button(self, wx.ID_CANCEL, "取消")
        btnSizer.AddButton(okBtn)
        btnSizer.AddButton(cancelBtn)
        btnSizer.Realize()
        sizer.Add(btnSizer, 0, wx.ALIGN_RIGHT | wx.ALL, 8)

        self.SetSizer(sizer)
        sizer.Fit(self)
        self.CenterOnParent()
        okBtn.SetDefault()

    def _onBrowse(self, evt):
        dlg = wx.DirDialog(self, "選擇匯出目錄", self._dirCtrl.GetValue(), style=wx.DD_DEFAULT_STYLE | wx.DD_DIR_MUST_EXIST)
        if dlg.ShowModal() == wx.ID_OK:
            self._dirCtrl.SetValue(dlg.GetPath())
        dlg.Destroy()

    def _onOk(self, evt):
        sec = _cfg()
        sec["exportDestination"] = "clipboard" if self._radioClipboard.GetValue() else "file"
        sec["exportDir"] = self._dirCtrl.GetValue()
        sec["exportFormat"] = "unicode" if self._radioUnicode.GetValue() else "brf"
        sec["addTimestamp"] = str(self._tsCheck.GetValue())
        sec["cellsPerLine"] = str(self._cellsSpin.GetValue())
        self.EndModal(wx.ID_OK)