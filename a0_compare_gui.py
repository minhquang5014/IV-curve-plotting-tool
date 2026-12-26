"""
Cửa sổ nhỏ: kéo thả file Good + file Fail → bấm Generate → ra file A0 compare (.xlsm) + ảnh tổng hợp.

- Good: template A0 có sẵn KGB (vd 'A0 template - KGB HPH.xlsm')
        hoặc file KGB đo gốc (.xlsx, mỗi sheet 1 pin) → tự tạo template từ template A0 gốc của ZJ.
- Fail: file đo gốc (.xlsx), đủ 86 pin hoặc chỉ vài pin.
- Kết quả lưu cạnh file Fail, tự đặt tên, không ghi đè.

Chạy: python a0_compare_gui.py
"""
import glob
import os
import queue
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except ImportError:  # vẫn chạy được, chỉ không kéo thả (bấm để chọn file)
    HAS_DND = False

import pandas as pd

from iv_curve_compare import BUNDLE_DIR, SCRIPT_DIR, default_config_path, default_path
from rma_to_a0 import auto_output, build_kgb_template, convert, overview_from_a0

GOOD_DEFAULT = "A0 template - KGB HPH.xlsm"
EXCEL_EXT = (".xlsx", ".xlsm", ".xls")


def find_base_template():
    """Template A0 gốc của ZJ (để tạo template khi Good là file KGB .xlsx)."""
    for d in (SCRIPT_DIR, os.path.dirname(SCRIPT_DIR), BUNDLE_DIR):
        hits = sorted(glob.glob(os.path.join(d, "A0完全一致模板*.xlsm")))
        if hits:
            return hits[0]
    return None


def is_a0_file(path):
    try:
        return {"KBB", "KGB"} <= set(pd.ExcelFile(path).sheet_names)
    except Exception:
        return False


def open_path(path):
    if sys.platform == "darwin":
        subprocess.Popen(["open", path])
    elif os.name == "nt":
        os.startfile(path)
    else:
        subprocess.Popen(["xdg-open", path])


def run_job(good, fail, log):
    """Trả về (file A0, ảnh tổng hợp)."""
    cfg = default_config_path()
    if is_a0_file(fail):
        raise ValueError("File Fail đang là file A0 đã chuyển đổi. Hãy thả file đo gốc (.xlsx).")
    if is_a0_file(good):
        template = good
    else:
        base = find_base_template()
        if not base:
            raise FileNotFoundError("Good là file KGB .xlsx nhưng không thấy template A0 gốc "
                                    "('A0完全一致模板*.xlsm') cạnh app để tạo template.")
        log("Good là file KGB đo gốc → đang tạo template A0...")
        template = os.path.join(tempfile.mkdtemp(), "A0 template - KGB HPH.xlsm")
        build_kgb_template(base, good, template, cfg, log=log)
    out = auto_output(template, fail)
    filled = convert(template, fail, out, cfg, log=log)
    png = overview_from_a0(out, config_file=cfg, log=log, only=filled)
    return out, png


class App:
    def __init__(self):
        self.root = TkinterDnD.Tk() if HAS_DND else tk.Tk()
        self.root.title("A0 IV Curve Compare")
        self.root.geometry("460x330")
        self.root.minsize(400, 300)
        self.q = queue.Queue()
        self.result = None
        self.files = {"good": default_path(GOOD_DEFAULT), "fail": None}

        pad = {"padx": 12, "pady": 5}
        hint = "Kéo thả file vào đây hoặc bấm để chọn" if HAS_DND else "Bấm để chọn file"
        self.zones = {}
        for key, title, color in (("good", "GOOD (KGB)", "#e3f0ff"), ("fail", "FAIL", "#fff0e0")):
            lbl = tk.Label(self.root, text="", bg=color, relief="groove", bd=2, height=3,
                           wraplength=420, justify="center", cursor="hand2")
            lbl.pack(fill="x", **pad)
            lbl.title, lbl.hint = title, hint
            lbl.bind("<Button-1>", lambda e, k=key: self.browse(k))
            if HAS_DND:
                lbl.drop_target_register(DND_FILES)
                lbl.dnd_bind("<<Drop>>", lambda e, k=key: self.on_drop(e, k))
            self.zones[key] = lbl
            self.refresh(key)

        row = tk.Frame(self.root)
        row.pack(fill="x", **pad)
        self.btn = tk.Button(row, text="Generate plot", font=("", 13, "bold"), command=self.start)
        self.btn.pack(side="left", expand=True, fill="x")
        self.open_btn = tk.Button(row, text="Mở file", state="disabled", command=self.open_result)
        self.open_btn.pack(side="left", padx=(8, 0))

        self.status = tk.Label(self.root, text="", fg="#444", wraplength=430, justify="left", anchor="w")
        self.status.pack(fill="both", expand=True, **pad)
        self.root.after(100, self.poll)

    # ---- chọn file ----
    def refresh(self, key):
        lbl, path = self.zones[key], self.files[key]
        name = os.path.basename(path) if path else "(chưa có file)"
        lbl.config(text=f"{lbl.title}\n{name}\n{lbl.hint}")

    def set_file(self, key, path):
        if not path.lower().endswith(EXCEL_EXT):
            messagebox.showwarning("File không hợp lệ", f"Không phải file Excel:\n{path}")
            return
        self.files[key] = path
        self.refresh(key)

    def on_drop(self, event, key):
        paths = [p for p in self.root.tk.splitlist(event.data) if p.lower().endswith(EXCEL_EXT)]
        if len(paths) >= 2:  # thả 2 file cùng lúc: file A0/.xlsm hoặc tên có 'KGB' là Good
            paths.sort(key=lambda p: not (p.lower().endswith(".xlsm") or "KGB" in os.path.basename(p).upper()))
            self.set_file("good", paths[0])
            self.set_file("fail", paths[1])
        elif paths:
            self.set_file(key, paths[0])

    def browse(self, key):
        p = filedialog.askopenfilename(title=f"Chọn file {key.upper()}",
                                       filetypes=[("Excel", "*.xlsx *.xlsm *.xls")])
        if p:
            self.set_file(key, p)

    # ---- chạy ----
    def start(self):
        good, fail = self.files["good"], self.files["fail"]
        if not good or not os.path.exists(good):
            return messagebox.showwarning("Thiếu file", "Chưa có file GOOD.")
        if not fail or not os.path.exists(fail):
            return messagebox.showwarning("Thiếu file", "Chưa có file FAIL.")
        self.btn.config(state="disabled", text="Đang chạy...")
        self.open_btn.config(state="disabled")
        self.status.config(text="", fg="#444")

        def work():
            try:
                self.q.put(("done", run_job(good, fail, lambda m: self.q.put(("log", m)))))
            except Exception as ex:
                self.q.put(("error", str(ex)))
        threading.Thread(target=work, daemon=True).start()

    def poll(self):
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == "log":
                    self.status.config(text=(self.status.cget("text") + "\n" + val).strip())
                else:
                    self.btn.config(state="normal", text="Generate plot")
                    if kind == "done":
                        self.result = val
                        self.open_btn.config(state="normal")
                        self.status.config(text=f"✔ Xong: {os.path.basename(val[0])}\n"
                                                f"Lưu tại: {os.path.dirname(val[0])}", fg="#1a7f37")
                    else:
                        self.status.config(text=f"✖ Lỗi: {val}", fg="#c62828")
        except queue.Empty:
            pass
        self.root.after(100, self.poll)

    def open_result(self):
        if self.result:
            out, png = self.result
            open_path(out)
            if png and os.path.exists(png):
                open_path(png)


if __name__ == "__main__":
    App().root.mainloop()
