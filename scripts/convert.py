#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
word-to-pdf-faithful · 保真 Word(.doc/.docx) -> PDF 转换

核心做法（已在本机实测验证）：
  用 MS Word / WPS 的 COM 自动化把文档另存为 PDF，原字体/排版/封面完全保留。
  LibreOffice 对带特殊标题字体的论文会字形错乱，因此不作为主力引擎。

安全设计：
  * 用 DispatchEx 创建独立 Office 实例，不劫持、不关闭用户已打开的文档。
  * 默认不强杀 Office/WPS 进程（避免误杀正在编辑的未保存内容）。
  * 默认不覆盖已存在的 PDF，需显式 --overwrite。

用法:
  python convert.py --input a.docx [--input b.doc ...] [--outdir DIR] [--json]
  python convert.py --input-dir DIR [--outdir DIR] [--json]
  python convert.py --input a.docx --engine wps --overwrite --json
"""
import os
import sys
import shutil
import subprocess
import argparse
import json
import tempfile
import glob

WD_FORMAT_PDF = 17          # wdFormatPDF / wdExportFormatPDF，跨版本稳定
VALID_EXT = (".doc", ".docx")


def ensure_pywin32():
    """COM 自动化依赖 pywin32。缺失时从官方 PyPI 自动安装。"""
    try:
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        print("[*] 未检测到 pywin32，尝试从官方 PyPI 安装...", file=sys.stderr)
        try:
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", "pywin32",
                 "--index-url", "https://pypi.org/simple"])
            import win32com.client  # noqa: F401
            return True
        except Exception as e:  # pragma: no cover
            print("pywin32 安装失败: %s" % e, file=sys.stderr)
            return False


def kill_stale_office():
    """显式调用才执行：强杀残留 Office/WPS 进程。可能丢失用户未保存内容。"""
    for proc in ("winword.exe", "wps.exe", "kwps.exe"):
        try:
            subprocess.run(["taskkill", "/F", "/IM", proc],
                           stdout=subprocess.DEVNULL,
                           stderr=subprocess.DEVNULL, timeout=10)
        except Exception:
            pass


def is_real_pdf(path):
    if not os.path.exists(path):
        return False
    with open(path, "rb") as f:
        return f.read(5) == b"%PDF-"


def drop_non_pdf(path):
    """删除引擎误写出的非 PDF 产物（如 OLE/DOC），避免留下假 PDF。"""
    if os.path.exists(path) and not is_real_pdf(path):
        try:
            os.remove(path)
        except Exception:
            pass


def export_pdf(doc, out_pdf):
    """依次尝试两种导出方式，返回成功的方法名或 None。"""
    abs_out = os.path.abspath(out_pdf)
    attempts = (
        ("SaveAs2", lambda: doc.SaveAs2(abs_out, FileFormat=WD_FORMAT_PDF)),
        ("ExportAsFixedFormat",
         lambda: doc.ExportAsFixedFormat(abs_out, WD_FORMAT_PDF)),
    )
    for name, fn in attempts:
        try:
            fn()
            if is_real_pdf(out_pdf):
                return name
        except Exception:
            pass
        drop_non_pdf(out_pdf)
    return None


def make_app(progid):
    """优先 DispatchEx 建独立实例；不支持时退回 Dispatch。"""
    import win32com.client
    try:
        return win32com.client.DispatchEx(progid)
    except Exception:
        return win32com.client.Dispatch(progid)


def convert_one(src, out_pdf, engines):
    """按 engines 顺序尝试。返回 (ok, engine, method, msg)。"""
    import pythoncom
    import win32com.client  # noqa: F401

    pythoncom.CoInitialize()
    last_err = ""
    try:
        for engine, progid in engines:
            app = None
            doc = None
            try:
                app = make_app(progid)
                try:
                    app.Visible = False
                except Exception:
                    pass
                doc = app.Documents.Open(os.path.abspath(src), ReadOnly=True)
                method = export_pdf(doc, out_pdf)
                if method:
                    return True, engine, method, "ok"
                last_err = "%s 两种导出方式均未产出合法 PDF" % engine
            except Exception as e:
                last_err = "%s: %s" % (engine, e)
            finally:
                # 只关闭本次自己打开的对象，绝不动用户已有的窗口
                try:
                    if doc is not None:
                        doc.Close(False)
                except Exception:
                    pass
                try:
                    if app is not None:
                        app.Quit()
                except Exception:
                    pass
        return False, "", "", last_err
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def page_info(out_pdf):
    """可选：用 pypdf 给页数与首页中文字数，用于快速判断未乱码。"""
    try:
        from pypdf import PdfReader
        r = PdfReader(out_pdf)
        txt = (r.pages[0].extract_text() or "") if r.pages else ""
        cjk = sum(1 for ch in txt if "\u4e00" <= ch <= "\u9fff")
        return len(r.pages), cjk
    except ImportError:
        return None, None
    except Exception:
        return None, None


def main():
    ap = argparse.ArgumentParser(
        description="保真 Word(.doc/.docx) -> PDF 转换（Word/WPS COM）")
    ap.add_argument("--input", action="append", default=[],
                    help="输入 doc/docx 文件，可多次指定")
    ap.add_argument("--input-dir", help="输入目录，转换其中所有 .doc/.docx")
    ap.add_argument("--outdir", help="输出目录，默认与输入同目录")
    ap.add_argument("--engine", choices=("auto", "word", "wps"), default="auto",
                    help="引擎：auto=Word优先再WPS（默认）；word / wps 为强制指定")
    ap.add_argument("--overwrite", action="store_true",
                    help="允许覆盖已存在的同名 PDF（默认跳过，零损失）")
    ap.add_argument("--kill-stale", action="store_true",
                    help="转前强杀残留 Office/WPS 进程；警告：会丢失用户未保存内容，"
                         "仅在确认无人正在编辑时启用")
    ap.add_argument("--json", action="store_true", help="输出机器可读 JSON")
    args = ap.parse_args()

    if not ensure_pywin32():
        print(json.dumps({"ok": False, "error": "pywin32 不可用且自动安装失败"},
                         ensure_ascii=False))
        sys.exit(2)

    files = list(args.input)
    if args.input_dir:
        for ext in ("*.docx", "*.doc"):
            files += glob.glob(os.path.join(args.input_dir, ext))
    files = [f for f in files
             if os.path.exists(f) and
             os.path.splitext(f)[1].lower() in VALID_EXT]
    files = list(dict.fromkeys(files))
    if not files:
        print(json.dumps({"ok": False, "error": "无有效输入文件（仅支持 .doc/.docx）"},
                         ensure_ascii=False))
        sys.exit(2)

    if args.kill_stale:
        kill_stale_office()

    engine_map = {
        "auto": (("Word", "Word.Application"), ("WPS", "KWPS.Application")),
        "word": (("Word", "Word.Application"),),
        "wps": (("WPS", "KWPS.Application"),),
    }
    engines = engine_map[args.engine]

    results = []
    for src in files:
        stem = os.path.splitext(os.path.basename(src))[0]
        outdir = args.outdir or os.path.dirname(os.path.abspath(src))
        os.makedirs(outdir, exist_ok=True)
        out_pdf = os.path.normpath(os.path.join(outdir, stem + ".pdf"))

        info = {"input": os.path.basename(src), "output": out_pdf,
                "status": None, "engine": None, "method": None, "msg": ""}

        if os.path.exists(out_pdf) and not args.overwrite:
            info["status"] = "skipped"
            info["msg"] = "目标 PDF 已存在；需覆盖请加 --overwrite"
            results.append(info)
            continue

        # 拷到 ASCII 临时目录，规避中文路径/文件名对嵌入字体的干扰
        tmpd = tempfile.mkdtemp(prefix="w2p_")
        tmpsrc = os.path.join(tmpd, "src" + os.path.splitext(src)[1])
        shutil.copy2(src, tmpsrc)

        ok, engine, method, msg = convert_one(tmpsrc, out_pdf, engines)
        try:
            shutil.rmtree(tmpd)
        except Exception:
            pass

        info.update({"status": "ok" if ok else "failed",
                     "engine": engine, "method": method, "msg": msg})
        if ok:
            info["size"] = os.path.getsize(out_pdf)
            pages, cjk = page_info(out_pdf)
            if pages is not None:
                info["pages"] = pages
                info["cjk_p1"] = cjk
            else:
                info["msg"] = "ok（未装 pypdf，跳过页数/中文校验）"
        results.append(info)

    n_ok = sum(1 for r in results if r["status"] == "ok")
    n_skip = sum(1 for r in results if r["status"] == "skipped")
    n_fail = sum(1 for r in results if r["status"] == "failed")

    if args.json:
        print(json.dumps({
            "ok": n_fail == 0,
            "ok_count": n_ok, "skipped": n_skip, "failed": n_fail,
            "total": len(results), "engine": args.engine,
            "results": results,
        }, ensure_ascii=False))
    else:
        for r in results:
            if r["status"] == "ok":
                extra = " (%s/%s, %d bytes, %s页, 首页%s中文字)" % (
                    r["engine"], r["method"], r["size"],
                    r.get("pages", "?"), r.get("cjk_p1", "?"))
                print("OK    " + r["input"] + " -> " + r["output"] + extra)
            elif r["status"] == "skipped":
                print("SKIP  " + r["input"] + " : " + r["msg"])
            else:
                print("FAIL  " + r["input"] + " : " + r["msg"])
        print("\n成功 %d / 跳过 %d / 失败 %d（共 %d）" %
              (n_ok, n_skip, n_fail, len(results)))
    # 退出码：0=无失败；1=有失败；2=环境/参数错误（见上）
    sys.exit(1 if n_fail else 0)


if __name__ == "__main__":
    main()
