#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CSV to Excel Batch Converter
批量 CSV 转 Excel 工具 - Mac 本地应用
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import threading
import chardet
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from pathlib import Path
import datetime

# ─────────────────────────────────────────────
# 颜色 & 尺寸常量
# ─────────────────────────────────────────────
BG_DARK     = "#1E2330"
BG_CARD     = "#252D3D"
BG_HOVER    = "#2E3850"
ACCENT      = "#4F8EF7"
ACCENT_DARK = "#3A70D4"
TEXT_PRI    = "#E8ECF4"
TEXT_SEC    = "#8B95A8"
SUCCESS     = "#4CAF87"
ERROR       = "#E05C5C"
WARNING     = "#F0A742"
BORDER      = "#313D52"

FONT_TITLE  = ("SF Pro Display", 20, "bold")
FONT_BODY   = ("SF Pro Text", 13)
FONT_SMALL  = ("SF Pro Text", 11)
FONT_MONO   = ("SF Mono", 11)


def detect_encoding(filepath: str) -> str:
    """检测文件编码，带回退策略"""
    with open(filepath, "rb") as f:
        raw = f.read(65536)
    result = chardet.detect(raw)
    encoding = result.get("encoding") or "utf-8"
    # 统一映射
    mapping = {
        "GB2312": "gbk", "GB18030": "gbk",
        "ASCII": "utf-8", "ISO-8859-1": "utf-8",
    }
    return mapping.get(encoding.upper(), encoding)


def csv_to_excel(csv_path: str, out_dir: str) -> tuple[bool, str]:
    """
    将单个 CSV 文件转换为 Excel。
    返回 (成功, 消息)
    """
    try:
        enc = detect_encoding(csv_path)
        # 尝试多种编码，避免读取失败
        for e in [enc, "utf-8-sig", "gbk", "latin-1"]:
            try:
                df = pd.read_csv(csv_path, encoding=e, dtype=str)
                break
            except Exception:
                continue
        else:
            return False, f"无法解码文件编码"

        base_name = Path(csv_path).stem
        out_path  = os.path.join(out_dir, base_name + ".xlsx")

        # 写入 Excel，保留原始字符串，避免 pandas 自动类型转换损坏数据
        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Sheet1")
            ws = writer.sheets["Sheet1"]
            _beautify_sheet(ws, df)

        return True, out_path

    except Exception as ex:
        return False, str(ex)


def _beautify_sheet(ws, df):
    """给工作表添加基础美化：标题行背景、列宽自适应、居中对齐"""
    header_fill = PatternFill("solid", fgColor="3A70D4")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    thin = Side(style="thin", color="D0D7E5")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx, col in enumerate(df.columns, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill   = header_fill
        cell.font   = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    # 数据行边框 + 居中
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border    = border
            cell.alignment = Alignment(vertical="center")

    # 自适应列宽（上限 50）
    for col_idx in range(1, df.shape[1] + 1):
        letter = get_column_letter(col_idx)
        max_len = len(str(df.columns[col_idx - 1]))
        for val in df.iloc[:, col_idx - 1].fillna(""):
            max_len = max(max_len, len(str(val)))
        ws.column_dimensions[letter].width = min(max_len + 4, 50)

    # 固定标题行
    ws.freeze_panes = "A2"


# ─────────────────────────────────────────────
# GUI
# ─────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("CSV → Excel 批量转换")
        self.geometry("860x620")
        self.minsize(720, 520)
        self.configure(bg=BG_DARK)
        self.resizable(True, True)

        self.file_list: list[str] = []
        self.out_dir   = tk.StringVar(value=str(Path.home() / "Downloads"))
        self.status    = tk.StringVar(value="准备就绪")

        self._build_ui()
        self._bind_dnd()

    # ── UI 构建 ──────────────────────────────
    def _build_ui(self):
        # 顶部标题栏
        header = tk.Frame(self, bg=BG_CARD, height=64)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(header, text="📊  CSV → Excel 批量转换",
                 font=FONT_TITLE, fg=TEXT_PRI, bg=BG_CARD,
                 padx=24).pack(side="left", pady=12)

        tk.Label(header, text="拖拽或选择 CSV 文件，一键转换为 Excel",
                 font=FONT_SMALL, fg=TEXT_SEC, bg=BG_CARD).pack(side="left")

        # 主体
        body = tk.Frame(self, bg=BG_DARK)
        body.pack(fill="both", expand=True, padx=20, pady=16)

        # 左侧：文件区
        left = tk.Frame(body, bg=BG_DARK)
        left.pack(side="left", fill="both", expand=True, padx=(0, 10))

        self._build_drop_zone(left)
        self._build_file_list(left)
        self._build_file_buttons(left)

        # 右侧：设置 + 日志
        right = tk.Frame(body, bg=BG_DARK, width=260)
        right.pack(side="right", fill="y")
        right.pack_propagate(False)

        self._build_settings(right)
        self._build_log(right)

        # 底部：进度 + 操作
        self._build_bottom()

    def _build_drop_zone(self, parent):
        zone = tk.Frame(parent, bg=BG_CARD, height=80,
                        highlightbackground=ACCENT, highlightthickness=1)
        zone.pack(fill="x", pady=(0, 10))
        zone.pack_propagate(False)
        self._drop_zone = zone

        tk.Label(zone, text="拖拽 CSV 文件到这里  或  点击下方「添加文件」",
                 font=FONT_BODY, fg=TEXT_SEC, bg=BG_CARD).pack(expand=True)

    def _build_file_list(self, parent):
        frame = tk.Frame(parent, bg=BG_DARK)
        frame.pack(fill="both", expand=True)

        tk.Label(frame, text="待转换文件", font=FONT_SMALL,
                 fg=TEXT_SEC, bg=BG_DARK).pack(anchor="w", pady=(0, 4))

        list_frame = tk.Frame(frame, bg=BG_CARD,
                              highlightbackground=BORDER, highlightthickness=1)
        list_frame.pack(fill="both", expand=True)

        scrollbar = ttk.Scrollbar(list_frame, orient="vertical")
        scrollbar.pack(side="right", fill="y")

        self.listbox = tk.Listbox(
            list_frame,
            bg=BG_CARD, fg=TEXT_PRI,
            selectbackground=ACCENT, selectforeground="white",
            font=FONT_MONO, borderwidth=0, highlightthickness=0,
            activestyle="none",
            yscrollcommand=scrollbar.set,
        )
        self.listbox.pack(fill="both", expand=True, padx=4, pady=4)
        scrollbar.config(command=self.listbox.yview)

    def _build_file_buttons(self, parent):
        btn_frame = tk.Frame(parent, bg=BG_DARK)
        btn_frame.pack(fill="x", pady=(8, 0))

        self._btn(btn_frame, "＋ 添加文件", self._add_files,
                  ACCENT, ACCENT_DARK).pack(side="left")
        self._btn(btn_frame, "✕ 移除选中", self._remove_selected,
                  BG_CARD, BG_HOVER, border=True).pack(side="left", padx=8)
        self._btn(btn_frame, "清空列表", self._clear_files,
                  BG_CARD, BG_HOVER, border=True).pack(side="left")

    def _build_settings(self, parent):
        card = tk.Frame(parent, bg=BG_CARD,
                        highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="x", pady=(0, 12))

        tk.Label(card, text="输出设置", font=("SF Pro Text", 12, "bold"),
                 fg=TEXT_PRI, bg=BG_CARD).pack(anchor="w", padx=12, pady=(10, 4))

        tk.Label(card, text="输出目录", font=FONT_SMALL,
                 fg=TEXT_SEC, bg=BG_CARD).pack(anchor="w", padx=12)

        row = tk.Frame(card, bg=BG_CARD)
        row.pack(fill="x", padx=12, pady=(2, 10))

        entry = tk.Entry(row, textvariable=self.out_dir,
                         bg=BG_DARK, fg=TEXT_PRI, insertbackground=TEXT_PRI,
                         font=FONT_SMALL, borderwidth=0, highlightthickness=0)
        entry.pack(side="left", fill="x", expand=True, ipady=4)

        self._btn(row, "选择", self._pick_out_dir,
                  ACCENT, ACCENT_DARK, padx=10).pack(side="right", padx=(6, 0))

    def _build_log(self, parent):
        tk.Label(parent, text="转换日志", font=FONT_SMALL,
                 fg=TEXT_SEC, bg=BG_DARK).pack(anchor="w", pady=(0, 4))

        log_frame = tk.Frame(parent, bg=BG_CARD,
                             highlightbackground=BORDER, highlightthickness=1)
        log_frame.pack(fill="both", expand=True)

        log_scroll = ttk.Scrollbar(log_frame, orient="vertical")
        log_scroll.pack(side="right", fill="y")

        self.log_text = tk.Text(
            log_frame,
            bg=BG_CARD, fg=TEXT_PRI,
            font=FONT_MONO, borderwidth=0, highlightthickness=0,
            state="disabled", wrap="word",
            yscrollcommand=log_scroll.set,
        )
        self.log_text.pack(fill="both", expand=True, padx=4, pady=4)
        log_scroll.config(command=self.log_text.yview)

        self.log_text.tag_config("ok",   foreground=SUCCESS)
        self.log_text.tag_config("err",  foreground=ERROR)
        self.log_text.tag_config("info", foreground=TEXT_SEC)

    def _build_bottom(self):
        bottom = tk.Frame(self, bg=BG_CARD, height=64)
        bottom.pack(fill="x", side="bottom")
        bottom.pack_propagate(False)

        inner = tk.Frame(bottom, bg=BG_CARD)
        inner.pack(expand=True)

        self.progress = ttk.Progressbar(inner, length=320, mode="determinate")
        self.progress.pack(side="left", padx=(0, 16), pady=18)

        tk.Label(inner, textvariable=self.status,
                 font=FONT_SMALL, fg=TEXT_SEC, bg=BG_CARD, width=24).pack(side="left")

        self.convert_btn = self._btn(
            inner, "▶  开始转换", self._start_convert,
            ACCENT, ACCENT_DARK, padx=24, pady=8,
            font=("SF Pro Text", 13, "bold"),
        )
        self.convert_btn.pack(side="right", padx=(16, 0))

        # 样式
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Horizontal.TProgressbar",
                        background=ACCENT, troughcolor=BG_DARK,
                        borderwidth=0, lightcolor=ACCENT, darkcolor=ACCENT)

    # ── 工具方法 ──────────────────────────────
    def _btn(self, parent, text, cmd, bg, active_bg,
             border=False, padx=16, pady=6, font=FONT_BODY):
        b = tk.Button(
            parent, text=text, command=cmd,
            bg=bg, fg=TEXT_PRI, activebackground=active_bg,
            activeforeground=TEXT_PRI,
            font=font, relief="flat", cursor="hand2",
            padx=padx, pady=pady,
            highlightthickness=1 if border else 0,
            highlightbackground=BORDER if border else bg,
        )
        b.bind("<Enter>", lambda e: b.config(bg=active_bg))
        b.bind("<Leave>", lambda e: b.config(bg=bg))
        return b

    def _log(self, msg, tag="info"):
        ts = datetime.datetime.now().strftime("%H:%M:%S")
        line = f"[{ts}] {msg}\n"
        self.log_text.config(state="normal")
        self.log_text.insert("end", line, tag)
        self.log_text.see("end")
        self.log_text.config(state="disabled")

    # ── 事件处理 ──────────────────────────────
    def _bind_dnd(self):
        """尝试绑定 tkinterdnd2 拖拽，若未安装则跳过"""
        try:
            from tkinterdnd2 import DND_FILES
            self._drop_zone.drop_target_register(DND_FILES)
            self._drop_zone.dnd_bind("<<Drop>>", self._on_drop)
        except Exception:
            pass

    def _on_drop(self, event):
        paths = self.tk.splitlist(event.data)
        self._add_paths([p for p in paths if p.lower().endswith(".csv")])

    def _add_files(self):
        paths = filedialog.askopenfilenames(
            title="选择 CSV 文件",
            filetypes=[("CSV 文件", "*.csv"), ("所有文件", "*.*")],
        )
        self._add_paths(list(paths))

    def _add_paths(self, paths):
        existing = set(self.file_list)
        added = 0
        for p in paths:
            if p not in existing:
                self.file_list.append(p)
                self.listbox.insert("end", os.path.basename(p))
                existing.add(p)
                added += 1
        if added:
            self.status.set(f"已添加 {len(self.file_list)} 个文件")

    def _remove_selected(self):
        sel = list(self.listbox.curselection())
        for i in reversed(sel):
            self.listbox.delete(i)
            del self.file_list[i]
        self.status.set(f"剩余 {len(self.file_list)} 个文件")

    def _clear_files(self):
        self.file_list.clear()
        self.listbox.delete(0, "end")
        self.status.set("列表已清空")

    def _pick_out_dir(self):
        d = filedialog.askdirectory(title="选择输出目录")
        if d:
            self.out_dir.set(d)

    # ── 转换逻辑 ──────────────────────────────
    def _start_convert(self):
        if not self.file_list:
            messagebox.showwarning("提示", "请先添加 CSV 文件")
            return
        out = self.out_dir.get()
        if not os.path.isdir(out):
            messagebox.showerror("错误", f"输出目录不存在：{out}")
            return

        self.convert_btn.config(state="disabled")
        self.progress["value"] = 0
        threading.Thread(target=self._convert_thread,
                         args=(list(self.file_list), out),
                         daemon=True).start()

    def _convert_thread(self, files, out_dir):
        total   = len(files)
        success = 0
        fail    = 0

        self._log(f"开始转换 {total} 个文件…")

        for idx, path in enumerate(files, 1):
            name = os.path.basename(path)
            self.status.set(f"转换中 {idx}/{total}: {name}")
            ok, msg = csv_to_excel(path, out_dir)
            if ok:
                success += 1
                self._log(f"✔ {name}", "ok")
            else:
                fail += 1
                self._log(f"✘ {name}  — {msg}", "err")

            self.progress["value"] = idx / total * 100
            self.update_idletasks()

        summary = f"完成！成功 {success} 个"
        if fail:
            summary += f"，失败 {fail} 个"
        self.status.set(summary)
        self._log(summary, "ok" if not fail else "err")
        self.convert_btn.config(state="normal")

        if fail == 0:
            messagebox.showinfo("转换完成", f"✅ 全部 {success} 个文件转换成功！\n输出目录：{out_dir}")
        else:
            messagebox.showwarning("转换完成",
                                   f"成功：{success} 个\n失败：{fail} 个\n请查看日志了解详情。")


if __name__ == "__main__":
    app = App()
    app.mainloop()
