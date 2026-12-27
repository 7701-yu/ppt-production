# -*- coding: utf-8 -*-
"""用 WPS 演示把 pptx 逐页导出 PNG（本技能默认渲染链路）。

用法：
    python render_pptx_wps.py <src.pptx> <out_dir> [--width 1280] [--height 720] [--pdf]
    python render_pptx_wps.py <src.pptx> <out_dir> --engine office   # 跨软件核对 / WPS 不可用时

为什么不用 New-Object -ComObject PowerPoint.Application：
    本机 HKCU 层把 PowerPoint.Application 覆盖成 WPS，直接 CoCreateInstance 会拉起 wpp.exe
    并弹窗；反过来，想用「真 MS Office」也不能靠 ProgID。所以本脚本显式按引擎启动对应
    exe（/Automation），再从 Running Object Table 取对象，并校验 app.Path 属于该引擎。

WPS 自动化的两个已知事实（2026-12-26 实测，见 kernel/master-notes.md）：
    1) 会拉起一个可见的 PP11FrameClass 窗口（标题「WPS 演示」），app.Visible 不能设为 False；
       导出期间屏幕上可能出现 WPS 窗口，导出结束即退出。
    2) 导出文件名是本地化的（幻灯片1.PNG）。本脚本统一改名为 slide-01.png，
       方便两个引擎逐页 md5 对照。

退出码：0 成功；2 用法或连接失败。
"""
import argparse
import os
import shutil
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
WPS_MONIKER = "KWPP.Application"
OFFICE_MONIKER = "PowerPoint.Application"


def _is_wps_path(path):
    p = (path or "").lower()
    return ("kingsoft" in p) or ("wps" in p)


def find_wps_exe():
    env = os.environ.get("WPS_EXE")
    if env and os.path.exists(env):
        return env
    try:
        import winreg
    except ImportError:
        winreg = None
    if winreg is not None:
        subs = (r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\wpp.exe",
                r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\wpp.exe")
        for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            for sub in subs:
                try:
                    with winreg.OpenKey(hive, sub) as k:
                        val, _ = winreg.QueryValueEx(k, None)
                    if val and os.path.exists(val):
                        return val
                except OSError:
                    pass
    guesses = [
        os.path.expandvars(r"%LOCALAPPDATA%\Kingsoft\WPS Office\office6\wpp.exe"),
        r"C:\Program Files\Kingsoft\WPS Office\office6\wpp.exe",
        r"C:\Program Files (x86)\Kingsoft\WPS Office\office6\wpp.exe",
    ]
    for g in guesses:
        if os.path.exists(g):
            return g
    return None


def _try_rot(moniker, want_wps):
    """从 ROT 取对象并验活；路径不属于目标引擎就当没有。"""
    try:
        import win32com.client as win32
    except ImportError:
        return None
    try:
        app = win32.GetActiveObject(moniker)
    except Exception:
        return None
    try:
        _ = app.Presentations.Count          # 只有方法往返才能证明实例活着
    except Exception:
        return None
    try:
        path = str(app.Path)
    except Exception:
        return None
    if _is_wps_path(path) != want_wps:
        return None
    return app


def attach(engine, timeout=120):
    """返回 (app, proc)。proc 为 None 表示复用了已有实例，不要 Quit。"""
    moniker = WPS_MONIKER if engine == "wps" else OFFICE_MONIKER
    want_wps = engine == "wps"
    app = _try_rot(moniker, want_wps)
    if app is not None:
        return app, None
    exe = find_wps_exe() if engine == "wps" else os.environ.get("OFFICE_EXE")
    if engine != "wps":
        exe = exe or r"C:\Program Files\Microsoft Office\Root\Office16\POWERPNT.EXE"
    if not exe or not os.path.exists(exe):
        raise RuntimeError("找不到 %s 可执行文件（可用环境变量 %s 指定）"
                           % ("WPS" if engine == "wps" else "MS Office",
                              "WPS_EXE" if engine == "wps" else "OFFICE_EXE"))
    proc = subprocess.Popen([exe, "/Automation"])
    deadline = time.time() + timeout
    while time.time() < deadline:
        app = _try_rot(moniker, want_wps)
        if app is not None:
            return app, proc
        if proc.poll() is not None:
            raise RuntimeError("%s 自动化实例启动后立刻退出（可能有残留实例吞掉了命令行）" % engine)
        time.sleep(1)
    try:
        proc.kill()
    except Exception:
        pass
    raise RuntimeError("附加 %s 超时（%ds）" % (engine, timeout))


def _normalize(src_dir, dst_dir):
    """把本地化导出名（幻灯片1.PNG）改成 slide-01.png，返回新路径列表。"""
    names = [n for n in os.listdir(src_dir)
             if n.lower().endswith((".png", ".jpg", ".jpeg"))]
    def key(n):
        digits = "".join(ch for ch in n if ch.isdigit())
        return (int(digits) if digits else 0, n)
    out = []
    for i, n in enumerate(sorted(names, key=key), 1):
        dst = os.path.join(dst_dir, "slide-%02d.png" % i)
        if os.path.exists(dst):
            os.remove(dst)
        shutil.move(os.path.join(src_dir, n), dst)
        out.append(dst)
    return out


def export_wps(src, out_dir, width=1280, height=720, pdf=False):
    """用 WPS 导出逐页 PNG（可选 PDF）。返回 {"engine","files","pdf"}。"""
    import win32com.client as win32  # noqa: F401  (attach 已 import)
    src = os.path.abspath(src)
    out_dir = os.path.abspath(out_dir)
    if not os.path.exists(src):
        raise RuntimeError("源文件不存在: %s" % src)
    os.makedirs(out_dir, exist_ok=True)
    tmp = os.path.join(out_dir, "_export_tmp")
    if os.path.isdir(tmp):
        shutil.rmtree(tmp, ignore_errors=True)
    os.makedirs(tmp, exist_ok=True)

    app, proc = attach("wps")
    pres = None
    res = {"engine": "wps", "files": [], "pdf": None}
    try:
        pres = app.Presentations.Open(src, True, False, False)
        pres.Export(tmp, "PNG", width, height)
        res["files"] = _normalize(tmp, out_dir)
        if pdf:
            pdf_path = os.path.join(out_dir, os.path.splitext(os.path.basename(src))[0] + ".pdf")
            if os.path.exists(pdf_path):
                os.remove(pdf_path)
            pres.SaveAs(pdf_path, 32)      # 32 = ppSaveAsPDF
            res["pdf"] = pdf_path if os.path.exists(pdf_path) else None
    finally:
        try:
            if pres is not None:
                pres.Close()
        except Exception:
            pass
        if proc is not None:              # 只关自己起的实例
            try:
                app.Quit()
            except Exception:
                pass
            try:
                proc.wait(timeout=15)
            except Exception:
                try:
                    proc.kill()
                except Exception:
                    pass
        shutil.rmtree(tmp, ignore_errors=True)
    return res


def export_office(src, out_dir, width=1280, height=720, pdf=False):
    """跨软件核对用：走已验证的 render_pptx.ps1（真实 MS Office，/Automation + ROT）。"""
    src = os.path.abspath(src)
    out_dir = os.path.abspath(out_dir)
    ps1 = os.path.join(HERE, "render_pptx.ps1")
    if not os.path.exists(ps1):
        raise RuntimeError("缺少 render_pptx.ps1")
    os.makedirs(out_dir, exist_ok=True)
    tmp = os.path.join(out_dir, "_export_tmp")
    if os.path.isdir(tmp):
        shutil.rmtree(tmp, ignore_errors=True)
    cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
           "-File", ps1, "-Src", src, "-Out", tmp,
           "-Width", str(width), "-Height", str(height)]
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0:
        raise RuntimeError("render_pptx.ps1 失败: %s" % ((r.stdout or "") + (r.stderr or ""))[-400:])
    files = _normalize(tmp, out_dir)
    shutil.rmtree(tmp, ignore_errors=True)
    res = {"engine": "office", "files": files, "pdf": None,
           "log": (r.stdout or "").strip().splitlines()[-3:]}
    if pdf:
        res["pdf"] = None
        res["pdf_note"] = "PDF 导出只在 WPS 引擎下实现；Office 引擎请另行另存为 PDF。"
    return res


def export_png(src, out_dir, engine="wps", width=1280, height=720, pdf=False):
    if engine == "office":
        return export_office(src, out_dir, width, height, pdf)
    return export_wps(src, out_dir, width, height, pdf)


def main():
    ap = argparse.ArgumentParser(description="pptx 逐页导出 PNG（默认 WPS）")
    ap.add_argument("src")
    ap.add_argument("out_dir")
    ap.add_argument("--engine", choices=("wps", "office"), default="wps")
    ap.add_argument("--width", type=int, default=1280)
    ap.add_argument("--height", type=int, default=720)
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    try:
        res = export_png(a.src, a.out_dir, a.engine, a.width, a.height, a.pdf)
    except Exception as e:
        print("render failed: %s" % e, file=sys.stderr)
        return 2
    print("engine: %s" % res["engine"])
    for f in res["files"]:
        print("  " + f)
    if res.get("pdf"):
        print("pdf: %s" % res["pdf"])
    if res.get("pdf_note"):
        print("note: %s" % res["pdf_note"])
    print("rendered: %s (%d pages)" % (os.path.abspath(a.out_dir), len(res["files"])))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())