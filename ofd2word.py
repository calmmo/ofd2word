# -*- coding: utf-8 -*-
"""
=============================================================================
 OFD 转 Word 本地化工具  (ofd2word.py)
=============================================================================
 功能：OFD -> PDF (easyofd) -> Word/.docx (pdf2docx)，带图形界面，双击即可运行。

 ---------------------------------------------------------------------------
 【环境依赖】先用 pip 安装以下第三方库（Python 3.8+，建议 3.10）：
 ---------------------------------------------------------------------------
     pip install easyofd
     pip install pdf2docx
     pip install pillow
     pip install pyinstaller        # 仅打包 exe 时需要，可后装

 说明：
   - easyofd  >= 0.4.x 为纯 Python 实现，通常【不再强依赖 poppler】；
     但个别老版本/OFD 特殊内容可能仍会用到系统字体或 pdf2image。
     本脚本会自动检测 poppler（pdftoppm/pdftotext）并把结果写进日志，
     若 easyofd 失败会【降级到本机 LibreOffice】命令行转换。
   - pdf2docx 依赖 PyMuPDF(fitz)，pip 会一并装上。
   - LibreOffice 降级仅作兜底：它转换 OFD 通常需要额外安装 OFD 插件，
     脚本里已给出清晰提示，不强制。

 ---------------------------------------------------------------------------
 【Windows 双击运行】
 ---------------------------------------------------------------------------
   方式一：装好上面的依赖后，直接双击本文件（需关联 .py 到 python.exe）。
   方式二：打包成 exe 后在无 Python 环境的内网电脑直接双击（见 README.md）。

 ---------------------------------------------------------------------------
 【字体 / 电子印章 注意】
 ---------------------------------------------------------------------------
   - 红头文件、发票常含"仿宋_GB2312、方正小标宋"等特殊字体，若 Windows
     缺字体，Word 里可能出现方块/乱码。脚本会在转换前尝试把系统已有中文字体
     补进 easyofd 字体目录做替换映射，并在日志里提示缺失字体。
   - 若 OFD 内含国密加密电子印章，纯代码解析可能丢失印章图层。转换完成后
     会弹出【人工核对】提醒，请务必检查印章、签名、版式是否完整。
=============================================================================
"""

import base64
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import traceback
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

# ---------------------------------------------------------------------------
# 版本兼容性：OFD 类在新版位于 easyofd.ofd，老版可直接 from easyofd import OFD
# ---------------------------------------------------------------------------
try:
    from easyofd.ofd import OFD  # 新版（>=0.4）
except ImportError:  # pragma: no cover - 老版本兼容
    try:
        from easyofd import OFD
    except ImportError:
        OFD = None

try:
    from pdf2docx import Converter  # 新版
except ImportError:  # pragma: no cover
    Converter = None


# ===========================================================================
# 一、环境检测
# ===========================================================================
def check_dependencies():
    """返回 (缺失库列表, 提示信息)。"""
    missing = []
    if OFD is None:
        missing.append("easyofd")
    if Converter is None:
        missing.append("pdf2docx")
    return missing


def find_poppler():
    """检测 PATH 中是否有 poppler 的 pdftoppm / pdftotext。"""
    found = []
    for exe in ("pdftoppm", "pdftotext"):
        if shutil.which(exe):
            found.append(exe)
    return found


def find_libreoffice():
    """在常见位置查找 LibreOffice 的 soffice 可执行文件。"""
    candidates = []
    if sys.platform == "win32":
        program_files = os.environ.get("ProgramFiles", r"C:\Program Files")
        program_files_x86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
        candidates = [
            Path(program_files) / "LibreOffice" / "program" / "soffice.exe",
            Path(program_files_x86) / "LibreOffice" / "program" / "soffice.exe",
        ]
    elif sys.platform == "darwin":  # macOS，便于开发调试
        candidates = [Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")]
    else:
        candidates = [Path("/usr/bin/soffice"), Path("/usr/lib/libreoffice/program/soffice")]

    which = shutil.which("soffice")
    if which:
        candidates.insert(0, Path(which))

    for c in candidates:
        if c.exists():
            return str(c)
    return None


# ===========================================================================
# 二、字体映射 / 替换
# ===========================================================================
# OFD 里常见字体名 -> Windows 系统字体文件名（按优先级）
FONT_MAP = {
    "宋体": ["simsun.ttc", "simsun.ttf"],
    "SimSun": ["simsun.ttc", "simsun.ttf"],
    "黑体": ["simhei.ttf"],
    "SimHei": ["simhei.ttf"],
    "仿宋": ["simfang.ttf", "fangsong.ttf"],
    "仿宋_GB2312": ["simfang.ttf", "fangsong.ttf"],
    "FangSong": ["simfang.ttf", "fangsong.ttf"],
    "楷体": ["simkai.ttf"],
    "楷体_GB2312": ["simkai.ttf"],
    "KaiTi": ["simkai.ttf"],
    "微软雅黑": ["msyh.ttc", "msyh.ttf"],
    "Microsoft YaHei": ["msyh.ttc", "msyh.ttf"],
    # 红头文件/公章常见字体：缺失时映射到相近系统字体
    "方正小标宋简体": ["simsun.ttc", "simhei.ttf"],
    "方正小标宋_GBK": ["simsun.ttc", "simhei.ttf"],
    "方正仿宋_GBK": ["simfang.ttf", "simsun.ttc"],
    "方正黑体_GBK": ["simhei.ttf", "simsun.ttc"],
    "华文中宋": ["simsun.ttc"],
    "华文仿宋": ["simfang.ttf", "simsun.ttc"],
}


def prepare_fonts(log):
    """
    字体替换策略：
      1) 找到 Windows 系统字体目录；
      2) 找到 easyofd 包内的字体目录；
      3) 把 FONT_MAP 里的系统字体补进 easyofd 字体目录（已存在则跳过）；
      4) 记录缺失字体到日志，提示用户。
    返回：缺失字体名列表。
    """
    missing = []
    win_dir = None
    if sys.platform == "win32":
        windir = os.environ.get("WINDIR", r"C:\Windows")
        win_dir = Path(windir) / "Fonts"
    elif sys.platform == "darwin":
        win_dir = Path("/System/Library/Fonts")

    # 定位 easyofd 字体目录
    easyofd_font_dir = None
    try:
        import easyofd
        pkg_dir = Path(easyofd.__file__).resolve().parent
        for sub in ("font", "fonts", "ttf", "parser_ofd/font", "resources/font"):
            d = pkg_dir / sub
            if d.exists() and d.is_dir():
                easyofd_font_dir = d
                break
    except Exception:
        pass

    for name, files in FONT_MAP.items():
        src = None
        if win_dir and win_dir.exists():
            for f in files:
                p = win_dir / f
                if p.exists():
                    src = p
                    break
        if src is None:
            missing.append(name)
            continue
        # 补进 easyofd 字体目录（让渲染阶段能找到）
        if easyofd_font_dir is not None:
            try:
                dst = easyofd_font_dir / src.name
                if not dst.exists():
                    shutil.copy2(src, dst)
            except Exception as e:
                log(f"[字体] 复制 {src.name} 失败（可忽略）：{e}")

    if missing:
        log("[字体] 系统缺少这些字体，转换后可能出现方块/乱码：")
        log("        " + "、".join(sorted(set(missing))))
        log("[字体] 建议安装对应字体，或联系对方提供原字体文件。")
    else:
        log("[字体] 常见中文字体检测通过。")
    if easyofd_font_dir:
        log(f"[字体] easyofd 字体目录：{easyofd_font_dir}")
    return missing


# ===========================================================================
# 三、核心转换逻辑
# ===========================================================================
def ofd_to_pdf_easyofd(ofd_path, pdf_path, log):
    """用 easyofd 把 OFD 转 PDF。兼容新旧 API。"""
    if OFD is None:
        raise RuntimeError("未安装 easyofd，请执行：pip install easyofd")

    raw = Path(ofd_path).read_bytes()
    ofd = OFD()

    # 官方 demo 主线：读文件 -> base64 字符串 -> ofd.read(b64) -> to_pdf()
    # 兼容策略：先按官方 base64 方式，再回退到 fmt='binary' 传 bytes（issue #36 用法）
    read_ok = False
    last_err = None
    try:
        b64 = base64.b64encode(raw).decode("ascii")
        ofd.read(b64, save_xml=False)
        read_ok = True
    except Exception as e:
        last_err = e

    if not read_ok:
        try:
            ofd.read(raw, fmt="binary")
            read_ok = True
        except Exception as e:
            last_err = e

    if not read_ok:
        raise RuntimeError(f"easyofd 读取 OFD 失败：{last_err}")

    try:
        pdf_bytes = ofd.to_pdf()
    except Exception as e:
        raise RuntimeError(f"easyofd 生成 PDF 失败：{e}")
    finally:
        try:
            ofd.del_data()  # 释放解析数据
        except Exception:
            pass

    if isinstance(pdf_bytes, str):
        pdf_bytes = pdf_bytes.encode("utf-8")
    Path(pdf_path).write_bytes(pdf_bytes)
    log(f"[easyofd] 已生成中间 PDF：{pdf_path}")


def ofd_to_pdf_libreoffice(ofd_path, pdf_dir, log):
    """
    降级策略：调用本机 LibreOffice 命令行把 OFD 转 PDF。
    注意：LibreOffice 原生对 OFD 支持有限，通常需要安装 OFD 插件；
    这里作为兜底，失败时把错误写进日志并抛出。
    """
    soffice = find_libreoffice()
    if not soffice:
        raise RuntimeError(
            "未找到 LibreOffice。降级转换需要先安装 LibreOffice，"
            "并安装支持 OFD 的插件（如 ofd 插件）。"
        )
    cmd = [
        soffice,
        "--headless",
        "--convert-to", "pdf",
        "--outdir", str(pdf_dir),
        str(ofd_path),
    ]
    log(f"[降级] 调用 LibreOffice：{' '.join(cmd)}")
    result = subprocess.run(
        cmd, capture_output=True, text=True, timeout=180,
        creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0,
    )
    if result.returncode != 0:
        raise RuntimeError(f"LibreOffice 转换失败：{result.stderr.strip() or result.stdout.strip()}")
    # 找生成的 pdf
    stem = Path(ofd_path).stem
    produced = Path(pdf_dir) / f"{stem}.pdf"
    if not produced.exists():
        raise RuntimeError("LibreOffice 未生成 PDF 文件（可能缺少 OFD 插件）。")
    return str(produced)


def pdf_to_docx(pdf_path, docx_path, log):
    """用 pdf2docx 把 PDF 转成流式排版的 Word。"""
    if Converter is None:
        raise RuntimeError("未安装 pdf2docx，请执行：pip install pdf2docx")
    cv = Converter(str(pdf_path))
    try:
        cv.convert(str(docx_path), start=0, end=None)
    finally:
        try:
            cv.close()
        except Exception:
            pass
    log(f"[pdf2docx] 已生成 Word：{docx_path}")


def convert_flow(src_path, out_docx, log):
    """完整转换流程：OFD -> (PDF) -> DOCX，含降级。"""
    src = Path(src_path)
    if not src.exists():
        raise FileNotFoundError(f"源文件不存在：{src}")

    out = Path(out_docx)
    out.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="ofd2word_") as tmp:
        tmp = Path(tmp)
        pdf_path = tmp / (src.stem + ".pdf")

        # 第一步：OFD -> PDF（若输入本身就是 PDF，则跳过）
        if src.suffix.lower() == ".pdf":
            log("[输入] 检测到 PDF，跳过 OFD->PDF，直接进入 Word 转换。")
            pdf_used = str(src)
        else:
            log("[1/2] OFD -> PDF（easyofd）...")
            try:
                ofd_to_pdf_easyofd(src, pdf_path, log)
                pdf_used = str(pdf_path)
            except Exception as e1:
                log(f"[easyofd] 失败：{e1}")
                log("[1/2] 尝试降级方案（LibreOffice）...")
                try:
                    pdf_used = ofd_to_pdf_libreoffice(src, tmp, log)
                except Exception as e2:
                    raise RuntimeError(
                        f"OFD 转 PDF 两种方案均失败：\n"
                        f"  easyofd: {e1}\n  LibreOffice: {e2}"
                    )

        # 第二步：PDF -> Word
        log("[2/2] PDF -> Word（pdf2docx）...")
        pdf_to_docx(pdf_used, out, log)

    size_kb = out.stat().st_size / 1024
    log(f"[完成] 输出文件：{out}（{size_kb:.1f} KB）")
    return out


# ===========================================================================
# 四、图形界面
# ===========================================================================
class App:
    def __init__(self, root):
        self.root = root
        self.root.title("OFD 转 Word 本地化工具")
        self.root.geometry("720x520")
        self.msg_queue = queue.Queue()
        self.converting = False

        self.src_var = tk.StringVar()
        self.out_var = tk.StringVar()

        frm = ttk.Frame(root, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)

        # 源文件
        ttk.Label(frm, text="源文件（.ofd / .pdf）：").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=self.src_var, width=64).grid(row=0, column=1, sticky="ew", padx=4)
        ttk.Button(frm, text="选择源文件", command=self.pick_src).grid(row=0, column=2, padx=4)

        # 输出路径
        ttk.Label(frm, text="输出 Word（.docx）：").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=self.out_var, width=64).grid(row=1, column=1, sticky="ew", padx=4)
        ttk.Button(frm, text="选择输出路径", command=self.pick_out).grid(row=1, column=2, padx=4)

        frm.columnconfigure(1, weight=1)

        # 转换按钮
        self.btn = ttk.Button(frm, text="开始转换", command=self.start)
        self.btn.grid(row=2, column=0, columnspan=3, pady=12, sticky="ew")

        # 日志区
        ttk.Label(frm, text="转换日志：").grid(row=3, column=0, sticky="nw", pady=(6, 2))
        self.log_box = scrolledtext.ScrolledText(frm, height=18, wrap=tk.WORD)
        self.log_box.grid(row=4, column=0, columnspan=3, sticky="nsew")
        frm.rowconfigure(4, weight=1)

        # 状态栏
        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(root, textvariable=self.status_var, anchor="w", padding=(6, 2)).pack(fill=tk.X)

        self._log("===== OFD 转 Word 工具已启动 =====")
        missing = check_dependencies()
        if missing:
            self._log("[警告] 缺少依赖：" + "、".join(missing))
            self._log("[警告] 请先执行 pip install " + " ".join(missing))
        poppler = find_poppler()
        self._log(f"[检测] poppler：{'已找到 ' + ', '.join(poppler) if poppler else '未找到（easyofd 新版本通常不需要）'}")
        soffice = find_libreoffice()
        self._log(f"[检测] LibreOffice（降级用）：{soffice or '未找到（建议安装以启用降级）'}")

        # 轮询日志队列
        self.root.after(100, self._drain_queue)

    # ---- GUI 辅助 ----
    def _log(self, text):
        self.msg_queue.put(text)

    def _drain_queue(self):
        try:
            while True:
                text = self.msg_queue.get_nowait()
                self.log_box.insert(tk.END, text + "\n")
                self.log_box.see(tk.END)
        except queue.Empty:
            pass
        self.root.after(100, self._drain_queue)

    def pick_src(self):
        path = filedialog.askopenfilename(
            title="选择 OFD 或 PDF 文件",
            filetypes=[("OFD/PDF 文件", "*.ofd *.pdf"), ("OFD 文件", "*.ofd"),
                       ("PDF 文件", "*.pdf"), ("所有文件", "*.*")],
        )
        if path:
            self.src_var.set(path)
            if not self.out_var.get():
                self.out_var.set(str(Path(path).with_suffix(".docx")))

    def pick_out(self):
        path = filedialog.asksaveasfilename(
            title="选择 Word 输出路径",
            defaultextension=".docx",
            filetypes=[("Word 文档", "*.docx")],
        )
        if path:
            if not path.lower().endswith(".docx"):
                path += ".docx"
            self.out_var.set(path)

    def start(self):
        if self.converting:
            return
        src = self.src_var.get().strip().strip('"')
        out = self.out_var.get().strip().strip('"')
        if not src:
            messagebox.showwarning("提示", "请先选择源文件。")
            return
        if not out:
            out = str(Path(src).with_suffix(".docx"))
            self.out_var.set(out)
        if Path(src).resolve() == Path(out).resolve():
            messagebox.showwarning("提示", "输出路径不能与源文件相同。")
            return

        self.converting = True
        self.btn.config(state=tk.DISABLED)
        self.status_var.set("正在转换，请稍候...")
        t = threading.Thread(target=self._worker, args=(src, out), daemon=True)
        t.start()

    def _worker(self, src, out):
        try:
            # 字体准备（失败不影响主流程）
            try:
                prepare_fonts(lambda m: self._log(m))
            except Exception as e:
                self._log(f"[字体] 字体准备跳过：{e}")

            out_path = convert_flow(src, out, lambda m: self._log(m))
            self.root.after(0, lambda: self._on_success(out_path))
        except Exception as e:
            err = f"{e}\n\n{traceback.format_exc()}"
            self._log("[错误] 转换失败：\n" + err)
            self.root.after(0, lambda: self._on_error(str(e)))
        finally:
            self.root.after(0, self._on_done)

    def _on_success(self, out_path):
        # 人工核对提醒（印章/签名/版式）
        messagebox.showwarning(
            "转换完成 - 请人工核对",
            f"Word 已生成：\n{out_path}\n\n"
            "请务必核对以下内容：\n"
            "  1. 电子印章 / 签名是否完整保留\n"
            "  2. 字体是否正常（有无方块或乱码）\n"
            "  3. 表格、版式是否错位\n\n"
            "（含国密加密的印章，纯代码解析可能丢失图层。）",
        )

    def _on_error(self, msg):
        messagebox.showerror("转换失败", f"转换失败：\n{msg}\n\n请查看日志了解详情。")

    def _on_done(self):
        self.converting = False
        self.btn.config(state=tk.NORMAL)
        self.status_var.set("就绪")


def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
