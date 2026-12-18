"""
IV Curve Compare - KGB vs FAIL

GUI:  python iv_curve_compare.py
CLI:  python iv_curve_compare.py KGB.xlsx FAIL.xlsx [PIN_NAME]

- Mỗi sheet trong file Excel = 1 pin (cột 'CH1 Voltage', 'CH1 Current').
- Chỉ plot các pin mà file FAIL có đo (khớp tên sheet với KGB, không phân biệt hoa/thường, khoảng trắng).
- Ảnh được lưu vào folder '<tên file FAIL>_IV' nằm cạnh file FAIL.
"""
import os
import sys
import queue
import threading

import pandas as pd
import matplotlib
matplotlib.use("Agg")
from matplotlib.figure import Figure
from matplotlib.backends.backend_agg import FigureCanvasAgg

KGB_FILENAME = "KGB-86PIN-IV-CURVE.xlsx"
FROZEN = getattr(sys, "frozen", False)

if FROZEN:
    # Thư mục chứa app: .exe nằm trực tiếp; trên Mac là folder chứa X.app
    exe_dir = os.path.dirname(os.path.abspath(sys.executable))
    if sys.platform == "darwin" and exe_dir.endswith(os.path.join("Contents", "MacOS")):
        exe_dir = os.path.dirname(os.path.dirname(os.path.dirname(exe_dir)))
    SCRIPT_DIR = exe_dir
    BUNDLE_DIR = getattr(sys, "_MEIPASS", exe_dir)  # file KGB đóng gói kèm app
else:
    SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
    BUNDLE_DIR = SCRIPT_DIR


def default_kgb_path():
    # Ưu tiên file KGB đặt cạnh app/script (để dễ thay KGB mới), sau đó tới bản đóng gói kèm app
    for d in (SCRIPT_DIR, os.path.dirname(SCRIPT_DIR), BUNDLE_DIR):
        p = os.path.join(d, KGB_FILENAME)
        if os.path.isfile(p):
            return p
    return os.path.join(SCRIPT_DIR, KGB_FILENAME)


def norm(name):
    return str(name).strip().upper()


def find_col(df, keyword):
    for c in df.columns:
        if keyword in str(c).lower():
            return c
    raise KeyError(f"không tìm thấy cột chứa '{keyword}'")


def load_iv(xl, sheet):
    df = xl.parse(sheet)
    v, i = find_col(df, "voltage"), find_col(df, "current")
    df = df[[v, i]].apply(pd.to_numeric, errors="coerce").dropna()
    return df[v].to_numpy(), df[i].to_numpy()


def output_dir_for(fail_file):
    base = os.path.splitext(os.path.basename(fail_file))[0]
    return os.path.join(os.path.dirname(os.path.abspath(fail_file)), f"{base}_IV")


def compare(kgb_file, fail_file, pin_name=None, log=print, progress=None):
    """Plot KGB vs FAIL cho các pin chung. Trả về đường dẫn folder output."""
    kgb_xl = pd.ExcelFile(kgb_file)
    fail_xl = pd.ExcelFile(fail_file)

    kgb_map = {norm(s): s for s in kgb_xl.sheet_names}
    fail_map = {norm(s): s for s in fail_xl.sheet_names}

    if pin_name:
        keys = [norm(pin_name)]
    else:
        # Giữ thứ tự sheet trong file FAIL
        keys = [norm(s) for s in fail_xl.sheet_names]

    matched = [k for k in keys if k in kgb_map and k in fail_map]
    missing_kgb = [fail_map.get(k, k) for k in keys if k in fail_map and k not in kgb_map]
    missing_fail = [k for k in keys if k not in fail_map]

    log(f"File FAIL có {len(fail_xl.sheet_names)} pin, KGB có {len(kgb_xl.sheet_names)} pin")
    log(f"→ Khớp được {len(matched)} pin để plot")
    if missing_kgb:
        log(f"⚠ Pin có trong FAIL nhưng không có trong KGB (bỏ qua): {', '.join(missing_kgb)}")
    if missing_fail:
        log(f"⚠ Pin không có trong FAIL: {', '.join(missing_fail)}")

    out_dir = output_dir_for(fail_file)
    os.makedirs(out_dir, exist_ok=True)
    fail_label = os.path.splitext(os.path.basename(fail_file))[0]

    ok = 0
    for n, key in enumerate(matched, 1):
        pin = str(kgb_map[key]).strip()  # tên chuẩn theo KGB
        try:
            kv, ki = load_iv(kgb_xl, kgb_map[key])
            fv, fi = load_iv(fail_xl, fail_map[key])

            fig = Figure(figsize=(8, 5))
            FigureCanvasAgg(fig)
            ax = fig.add_subplot(111)
            ax.plot(kv, ki, lw=2, label="KGB")
            ax.plot(fv, fi, lw=2, label=f"FAIL ({fail_label})")
            ax.set_title(f"IV Curve - {pin}")
            ax.set_xlabel("Voltage (V)")
            ax.set_ylabel("Current (A)")
            ax.grid(True, alpha=0.3)
            ax.legend()
            ax.ticklabel_format(axis="y", style="sci", scilimits=(0, 0))
            fig.tight_layout()
            out = os.path.join(out_dir, f"{pin}_IV.png")
            fig.savefig(out, dpi=200)
            ok += 1
            log(f"Saved: {pin}_IV.png")
        except Exception as e:
            log(f"Skip {pin}: {e}")
        if progress:
            progress(n, len(matched))

    log(f"✔ Xong {ok}/{len(matched)} ảnh → {out_dir}")
    return out_dir


# ---------------------------------------------------------------- GUI
def run_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    import subprocess

    root = tk.Tk()
    root.title("IV Curve Compare - KGB vs FAIL")
    root.geometry("760x480")

    kgb_var = tk.StringVar(value=default_kgb_path())
    fail_var = tk.StringVar()
    pin_var = tk.StringVar()
    msgs = queue.Queue()
    state = {"out_dir": None}

    frm = ttk.Frame(root, padding=12)
    frm.pack(fill="both", expand=True)
    frm.columnconfigure(1, weight=1)

    def browse(var, title):
        init = os.path.dirname(var.get()) if var.get() else SCRIPT_DIR
        p = filedialog.askopenfilename(
            title=title, initialdir=init,
            filetypes=[("Excel", "*.xlsx *.xls"), ("All files", "*.*")])
        if p:
            var.set(p)

    ttk.Label(frm, text="File KGB (Good):").grid(row=0, column=0, sticky="w", pady=4)
    ttk.Entry(frm, textvariable=kgb_var).grid(row=0, column=1, sticky="ew", padx=6)
    ttk.Button(frm, text="Browse...", command=lambda: browse(kgb_var, "Chọn file KGB")
               ).grid(row=0, column=2)

    ttk.Label(frm, text="File FAIL:").grid(row=1, column=0, sticky="w", pady=4)
    ttk.Entry(frm, textvariable=fail_var).grid(row=1, column=1, sticky="ew", padx=6)
    ttk.Button(frm, text="Import...", command=lambda: browse(fail_var, "Chọn file FAIL")
               ).grid(row=1, column=2)

    ttk.Label(frm, text="Pin (tùy chọn):").grid(row=2, column=0, sticky="w", pady=4)
    ttk.Entry(frm, textvariable=pin_var, width=12).grid(row=2, column=1, sticky="w", padx=6)
    ttk.Label(frm, text="để trống = plot tất cả pin mà file FAIL có đo",
              foreground="gray").grid(row=2, column=1, sticky="w", padx=(110, 0))

    btns = ttk.Frame(frm)
    btns.grid(row=3, column=0, columnspan=3, sticky="w", pady=8)
    run_btn = ttk.Button(btns, text="▶ Run")
    run_btn.pack(side="left")
    open_btn = ttk.Button(btns, text="Mở folder ảnh", state="disabled")
    open_btn.pack(side="left", padx=6)

    pbar = ttk.Progressbar(frm, mode="determinate")
    pbar.grid(row=4, column=0, columnspan=3, sticky="ew")

    logbox = tk.Text(frm, height=14, wrap="word")
    logbox.grid(row=5, column=0, columnspan=3, sticky="nsew", pady=(8, 0))
    frm.rowconfigure(5, weight=1)

    def log(s):
        msgs.put(("log", s))

    def poll():
        try:
            while True:
                kind, val = msgs.get_nowait()
                if kind == "log":
                    logbox.insert("end", val + "\n")
                    logbox.see("end")
                elif kind == "progress":
                    n, total = val
                    pbar["maximum"] = max(total, 1)
                    pbar["value"] = n
                elif kind == "done":
                    run_btn["state"] = "normal"
                    if val:
                        state["out_dir"] = val
                        open_btn["state"] = "normal"
        except queue.Empty:
            pass
        root.after(100, poll)

    def worker(kgb, fail, pin):
        out = None
        try:
            out = compare(kgb, fail, pin or None, log=log,
                          progress=lambda n, t: msgs.put(("progress", (n, t))))
        except Exception as e:
            log(f"✖ Lỗi: {e}")
        msgs.put(("done", out))

    def on_run():
        kgb, fail = kgb_var.get().strip(), fail_var.get().strip()
        if not os.path.isfile(kgb):
            messagebox.showerror("Lỗi", f"Không tìm thấy file KGB:\n{kgb}")
            return
        if not os.path.isfile(fail):
            messagebox.showerror("Lỗi", "Hãy import file FAIL trước.")
            return
        logbox.delete("1.0", "end")
        pbar["value"] = 0
        run_btn["state"] = "disabled"
        open_btn["state"] = "disabled"
        threading.Thread(target=worker, args=(kgb, fail, pin_var.get().strip()),
                         daemon=True).start()

    def on_open():
        d = state["out_dir"]
        if not d:
            return
        if sys.platform == "darwin":
            subprocess.run(["open", d])
        elif sys.platform.startswith("win"):
            os.startfile(d)
        else:
            subprocess.run(["xdg-open", d])

    run_btn["command"] = on_run
    open_btn["command"] = on_open
    poll()
    root.mainloop()


if __name__ == "__main__":
    if len(sys.argv) >= 3:
        compare(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
    else:
        run_gui()
