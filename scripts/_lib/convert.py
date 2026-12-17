# -*- coding: utf-8 -*-
"""
report-format —— .doc → .docx 转换（借 WPS / Word 的 COM 接口）。

为什么用 COM 而不是纯 Python 库：
  `.doc`（旧二进制格式）纯 Python 解析极易丢版式，而集团素材里大量是 .doc。

稳定性设计（都是实测踩坑后加的，别删）：
  1) COM 是**单实例有状态**资源。反复 `Dispatch()` 会搅乱底层连接，
     实测表现为"第一次转换成功、之后全部失败"。因此**只连一次并长期持有**。
  2) 缓存实例必须**每次探活**（`Documents.Count`）——WPS 进程可能已被关闭，
     失效的代理会让转换能力"静默永久失效"。
  3) 失败重试 + 指数退避 + 重建引擎。
  4) "引擎不支持"与"实例失效"必须区分：PDF 打不开是能力限制，重试没意义。
"""
from __future__ import annotations

import os
import threading
import time

WD_FORMAT_DOCX = 16

_CACHE = {"app": None, "name": None}
_LOCK = threading.RLock()


class ConvertError(RuntimeError):
    """转换失败（可重试，例如实例争用、瞬时冲突）。"""


class UnsupportedFormat(ConvertError):
    """当前引擎不支持这种输入 —— 重试没有意义。"""


def _start():
    import win32com.client as wc
    try:
        import pythoncom
        try:
            pythoncom.CoInitialize()
        except Exception:
            pass
    except Exception:
        pass
    last = None
    for pid, name in (("KWPS.Application", "WPS"), ("Word.Application", "Word")):
        try:
            app = wc.Dispatch(pid)
            try:
                app.Visible = False
            except Exception:
                pass
            try:
                app.DisplayAlerts = 0
            except Exception:
                pass
            _ = app.Documents.Count          # 立刻做一次真实调用确认可用
            _CACHE["app"], _CACHE["name"] = app, name
            return True
        except Exception as e:
            last = e
            _CACHE["app"], _CACHE["name"] = None, None
    if last is not None:
        import sys
        sys.stderr.write("[convert] 未能连接 Office COM：%s\n" % last)
    return False


def get_engine():
    """返回 (名称, app) 或 (None, None)。"""
    with _LOCK:
        if _CACHE["app"] is not None:
            try:
                _ = _CACHE["app"].Documents.Count      # 廉价探活
                return _CACHE["name"], _CACHE["app"]
            except Exception:
                _CACHE["app"], _CACHE["name"] = None, None
        if _CACHE["app"] is None:
            _start()
        return _CACHE["name"], _CACHE["app"]


def reset_engine():
    _CACHE["app"], _CACHE["name"] = None, None


def _convert_once(src: str, dst: str, fmt: int = WD_FORMAT_DOCX) -> str:
    name, app = get_engine()
    if app is None:
        raise ConvertError("未找到可用的 WPS / Word COM 接口（请安装 WPS 或 Office）")
    src, dst = os.path.abspath(src), os.path.abspath(dst)
    if os.path.exists(dst):
        try:
            os.remove(dst)
        except OSError:
            pass
    try:
        doc = app.Documents.Open(src, ReadOnly=True, ConfirmConversions=False)
    except Exception as e:
        raise ConvertError("打开文档失败（%s）：%s" % (os.path.basename(src), e))
    if doc is None:
        raise UnsupportedFormat(
            "当前 Office 引擎（%s）无法通过自动化接口打开该文件" % (name or "未知"))
    try:
        try:
            doc.SaveAs2(dst, FileFormat=fmt)
        except Exception:
            doc.SaveAs(dst, FileFormat=fmt)
    finally:
        try:
            doc.Close(0)
        except Exception:
            pass
    if not os.path.isfile(dst):
        raise ConvertError("转换后文件未生成：%s" % dst)
    return dst


def convert(src: str, dst: str, fmt: int = WD_FORMAT_DOCX, retries: int = 3) -> str:
    last = None
    for i in range(max(1, retries)):
        with _LOCK:
            try:
                return _convert_once(src, dst, fmt)
            except UnsupportedFormat:
                raise                       # 立刻上抛，重试解决不了能力问题
            except Exception as e:
                last = e
                reset_engine()
        time.sleep(0.8 * (2 ** i))
    raise ConvertError("格式转换失败（已重试 %d 次）：%s" % (retries, last))


def ensure_docx(path: str, out_dir: str = None) -> str:
    """
    保证拿到一个 .docx：已是 docx 直接返回；.doc/.rtf/.wps 走 COM 转换。

    转换失败**不静默降级** —— 拿 .doc 当 .docx 解析只会产生难懂的底层报错。
    """
    path = os.path.abspath(path)
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return path
    if ext not in (".doc", ".rtf", ".wps"):
        raise ValueError("暂不支持的输入格式：%s（请提供 .docx 或 .doc）" % ext)
    base = os.path.splitext(os.path.basename(path))[0]
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
        out = os.path.join(out_dir, base + ".converted.docx")
    else:
        out = os.path.splitext(path)[0] + ".converted.docx"
    try:
        return convert(path, out)
    except Exception:
        if out_dir is None:
            import tempfile
            alt = os.path.join(tempfile.gettempdir(), base + ".converted.docx")
            return convert(path, alt)
        raise


if __name__ == "__main__":
    name, app = get_engine()
    print("engine=%s" % name)
    if app is not None:
        try:
            print("version=%s  openDocs=%d" % (app.Version, app.Documents.Count))
        except Exception:
            pass
