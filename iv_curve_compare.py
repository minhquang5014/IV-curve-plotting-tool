"""
IV Curve Compare - KGB vs FAIL

GUI:  python iv_curve_compare.py
CLI:  python iv_curve_compare.py KGB.xlsx FAIL.xlsx [PIN|-] [CONFIG.xlsx] ["A7,A18,..."]
      (tham số cuối = pin căn chỉnh FAIL theo KGB, ảnh ghi chú 'aligned', lưu folder *_IV_aligned)

- Mỗi sheet trong file Excel = 1 pin (cột 'CH1 Voltage', 'CH1 Current').
- Tên sheet có thể là Location (U9, aa15...) hoặc số No (73, 74...). Số No được đổi
  sang Location theo file config (cột No / Location / Pin name).
- Sheet có hậu tố như '74-KGB', '74-retest' được coi là cùng pin 74 và vẽ chung 1 ảnh.
- Pin nguồn mà KGB không đo (vd U10) sẽ dùng KGB của pin cùng tên net (vd U9 - VDD_BUCK0).
- Ảnh lưu vào folder '<tên file FAIL>_IV' nằm cạnh file FAIL, tên ảnh '<Location>_<Pin name>_IV.png'.
"""
import os
import re
import sys
import queue
import threading

import pandas as pd
import matplotlib
matplotlib.use("Agg")
from matplotlib.figure import Figure
from matplotlib.backends.backend_agg import FigureCanvasAgg

KGB_FILENAME = "KGB-86PIN-IV-CURVE.xlsx"
CONFIG_FILENAME = "IV_curve_config.xlsx"
FROZEN = getattr(sys, "frozen", False)

if FROZEN:
    # Thư mục chứa app: .exe nằm trực tiếp; trên Mac là folder chứa X.app
    exe_dir = os.path.dirname(os.path.abspath(sys.executable))
    if sys.platform == "darwin" and exe_dir.endswith(os.path.join("Contents", "MacOS")):
        exe_dir = os.path.dirname(os.path.dirname(os.path.dirname(exe_dir)))
    SCRIPT_DIR = exe_dir
    BUNDLE_DIR = getattr(sys, "_MEIPASS", exe_dir)  # file đóng gói kèm app
else:
    SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
    BUNDLE_DIR = SCRIPT_DIR


def default_path(filename):
    # Ưu tiên file đặt cạnh app/script (để dễ thay file mới), sau đó tới bản đóng gói kèm app
    for d in (SCRIPT_DIR, os.path.dirname(SCRIPT_DIR), BUNDLE_DIR):
        p = os.path.join(d, filename)
        if os.path.isfile(p):
            return p
    return os.path.join(SCRIPT_DIR, filename)


def default_kgb_path():
    return default_path(KGB_FILENAME)


def default_config_path():
    return default_path(CONFIG_FILENAME)


def norm(name):
    return str(name).strip().upper()


# ---------------------------------------------------------------- config
class PinConfig:
    """Bảng No <-> Location <-> Pin name. Không có config thì chỉ dùng Location."""

    def __init__(self, path=None):
        self.no_to_loc, self.loc_to_no, self.loc_to_name = {}, {}, {}
        if not path or not os.path.isfile(path):
            return
        df = pd.read_excel(path)
        cols = {str(c).strip().lower(): c for c in df.columns}
        c_no = next((cols[k] for k in cols if k in ("no", "no.", "stt", "#")), None)
        c_loc = next((cols[k] for k in cols if "location" in k or k in ("pin#", "pin")), None)
        c_name = next((cols[k] for k in cols if "name" in k), None)
        if c_loc is None:
            raise KeyError("file config thiếu cột 'Location'")
        for _, r in df.iterrows():
            if pd.isna(r[c_loc]):
                continue
            loc = norm(r[c_loc])
            if c_no is not None and not pd.isna(r[c_no]):
                no = str(int(r[c_no])) if isinstance(r[c_no], (int, float)) else str(r[c_no]).strip()
                self.no_to_loc[no] = loc
                self.loc_to_no[loc] = no
            if c_name is not None and not pd.isna(r[c_name]):
                self.loc_to_name[loc] = str(r[c_name]).strip()

    def __len__(self):
        return len(self.loc_to_no) or len(self.loc_to_name)

    def name(self, loc):
        return self.loc_to_name.get(loc, "")

    def resolve(self, token):
        """'73' -> 'K9', 'k9' -> 'K9', 'VDD_BUCK1' -> 'K9' (pin đầu tiên có tên đó)."""
        t = norm(token)
        if t.isdigit() and t in self.no_to_loc:
            return self.no_to_loc[t]
        if t.isdigit():
            return None
        for loc, nm in self.loc_to_name.items():
            if norm(nm) == t and t not in self.loc_to_no:
                return loc
        return t


SHEET_RE = re.compile(r"^\s*([A-Za-z]{0,2}\d+)\s*(?:[-_ (]\s*(.*?)\)?\s*)?$")


def split_sheet(sheet):
    """'74-KGB' -> ('74', 'KGB'), 'AA17' -> ('AA17', ''), 'Sheet1' -> (None, '')."""
    m = SHEET_RE.match(str(sheet))
    if not m:
        return None, ""
    return m.group(1), (m.group(2) or "").strip()


def group_sheets(sheet_names, cfg):
    """Trả về ({location: [(sheet, suffix), ...]}, [sheet không nhận được])."""
    groups, unknown = {}, []
    for s in sheet_names:
        base, suffix = split_sheet(s)
        loc = cfg.resolve(base) if base else None
        if not loc:
            unknown.append(str(s))
            continue
        groups.setdefault(loc, []).append((s, suffix))
    return groups, unknown


# ---------------------------------------------------------------- data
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


def safe_filename(s):
    return re.sub(r'[\\/:*?"<>|]+', "_", s).strip()


def fit_align(kv, ki, fv, fi):
    """Tìm V' = a*V + b cho đường FAIL để khớp KGB nhất (dòng điện giữ nguyên)."""
    import numpy as np
    # Pin chỉ có 2 cụm điểm ở mức giới hạn dòng (vd ANT nối GND): khớp 2 cụm với nhau
    if len(np.unique(np.round(fi, 6))) <= 3 and (fi < 0).any() and (fi > 0).any():
        fl, fh, kl, kh = fv[fi < 0].mean(), fv[fi > 0].mean(), kv[ki < 0].mean(), kv[ki > 0].mean()
        a = (kh - kl) / (fh - fl) if fh != fl else 1.0
        return a, kl - a * fl
    k = pd.DataFrame({"v": kv, "i": ki}).groupby("v", as_index=False).mean()
    kv_s, ki_s = k["v"].to_numpy(), k["i"].to_numpy()

    def err(a, b):
        return float(np.mean((np.interp(a * fv + b, kv_s, ki_s) - fi) ** 2))

    best = (1.0, 0.0, err(1.0, 0.0))
    span = (kv_s.max() - kv_s.min()) or 1.0
    a_grid, b_grid = np.geomspace(0.2, 5, 121), np.linspace(-0.15, 0.15, 61) * span
    for _ in range(3):  # tìm thô rồi thu hẹp dần
        for a in a_grid:
            for b in b_grid:
                e = err(a, b)
                if e < best[2]:
                    best = (a, b, e)
        a0, b0 = best[0], best[1]
        a_grid = a0 * np.geomspace(0.9, 1.11, 41)
        b_grid = b0 + np.linspace(-1, 1, 41) * (b_grid[1] - b_grid[0])
    return best[0], best[1]


def parse_pin_list(text, cfg):
    """'A7, A18; AA11 21' -> {'A7','A18','AA11','R10'} (nhận Location / No / Pin name)."""
    out = set()
    for tok in re.split(r"[,;\s]+", text or ""):
        if not tok:
            continue
        names = [l for l, n in cfg.loc_to_name.items() if norm(n) == norm(tok)]
        loc = cfg.resolve(tok)
        out.update(names or ([loc] if loc else []))
    return out


def save_overview(items, fail_label, path, ncols=8):
    """Ghép tất cả pin vào 1 ảnh dạng lưới. items = [(tiêu đề, [(x, y, màu), ...]), ...]"""
    import math
    from matplotlib.lines import Line2D
    nrows = math.ceil(len(items) / ncols)
    head = 0.9  # inch dành cho tiêu đề + chú thích
    H = nrows * 2.3 + head
    fig = Figure(figsize=(ncols * 3.0, H))
    FigureCanvasAgg(fig)
    for k, (title, lines) in enumerate(items):
        ax = fig.add_subplot(nrows, ncols, k + 1)
        for x, y, color in lines:
            ax.plot(x, y, lw=1.2, color=color)
        ax.set_title(title, fontsize=7.5, fontweight="bold")
        ax.tick_params(labelsize=5.5, length=2)
        ax.grid(True, alpha=0.3, lw=0.5)
        ax.ticklabel_format(axis="y", style="sci", scilimits=(0, 0))
        ax.yaxis.get_offset_text().set_fontsize(5.5)
    fig.suptitle(f"IV Curve Overview - {fail_label}  ({len(items)} pins)   |   "
                 "x: Voltage (V), y: Current (A)", fontsize=13, fontweight="bold",
                 y=1 - 0.12 / H, va="top")
    fig.legend(handles=[Line2D([], [], color="C0", lw=2, label="KGB"),
                        Line2D([], [], color="C1", lw=2, label=f"FAIL ({fail_label})")],
               loc="upper center", bbox_to_anchor=(0.5, 1 - 0.45 / H),
               ncol=2, fontsize=10, frameon=False)
    if any(t.endswith("*") for t, _ in items):
        fig.text(0.99, 0.002, "* FAIL curve adjusted", ha="right", va="bottom",
                 fontsize=7, color="#999999")
    fig.tight_layout(rect=(0, 0, 1, 1 - head / H), h_pad=0.6, w_pad=0.4)
    fig.savefig(path, dpi=180)


def compare(kgb_file, fail_file, pin_name=None, config_file=None, log=print, progress=None,
            align_pins=None):
    """Plot KGB vs FAIL cho các pin mà file FAIL có đo. Trả về đường dẫn folder output."""
    cfg = PinConfig(config_file)
    if config_file and len(cfg):
        log(f"Config: {len(cfg)} pin ({os.path.basename(config_file)})")
    elif config_file:
        log("⚠ Không đọc được file config → chỉ khớp theo tên Location")

    kgb_xl = pd.ExcelFile(kgb_file)
    fail_xl = pd.ExcelFile(fail_file)
    kgb_groups, _ = group_sheets(kgb_xl.sheet_names, cfg)
    fail_groups, fail_unknown = group_sheets(fail_xl.sheet_names, cfg)

    # KGB: mỗi location lấy 1 sheet, ưu tiên sheet không có hậu tố
    kgb_sheet = {loc: sorted(v, key=lambda x: x[1] != "")[0][0] for loc, v in kgb_groups.items()}

    locs = list(fail_groups)
    if pin_name:
        want = cfg.resolve(pin_name)
        by_name = [l for l in locs if norm(cfg.name(l)) == norm(pin_name)]
        locs = by_name or [l for l in locs if l == want]
        if not locs:
            log(f"✖ File FAIL không có pin '{pin_name}'")
    if len(cfg) and cfg.loc_to_no:
        locs.sort(key=lambda l: int(cfg.loc_to_no.get(l, 10**6)))

    log(f"File FAIL: {len(fail_groups)} pin, KGB: {len(kgb_sheet)} pin → plot {len(locs)} pin")
    if fail_unknown and not pin_name:
        log(f"⚠ Sheet không nhận ra pin (bỏ qua): {', '.join(fail_unknown)}")

    align = parse_pin_list(align_pins, cfg) if align_pins else set()
    out_dir = output_dir_for(fail_file)
    if align:
        out_dir += "_aligned"  # giữ nguyên folder ảnh gốc
        log(f"Căn chỉnh FAIL theo KGB cho: {', '.join(sorted(align))}")
    os.makedirs(out_dir, exist_ok=True)
    fail_label = os.path.splitext(os.path.basename(fail_file))[0]

    ok = 0
    overview = []  # dữ liệu để vẽ ảnh tổng hợp
    for n, loc in enumerate(locs, 1):
        pname = cfg.name(loc)
        no = cfg.loc_to_no.get(loc)
        try:
            # KGB: cùng location, nếu không có thì pin khác cùng tên net
            kgb_ref, kgb_note = kgb_sheet.get(loc), ""
            if kgb_ref is None and pname:
                twin = next((l for l in kgb_sheet if cfg.name(l) == pname), None)
                if twin:
                    kgb_ref, kgb_note = kgb_sheet[twin], f" ({twin}, same net)"
                    log(f"  {loc}: KGB không đo → dùng KGB của {twin} ({pname})")

            fig = Figure(figsize=(8, 5))
            FigureCanvasAgg(fig)
            ax = fig.add_subplot(111)
            lines = []
            if kgb_ref is not None:
                kv, ki = load_iv(kgb_xl, kgb_ref)
                ax.plot(kv, ki, lw=2, label=f"KGB{kgb_note}")
                lines.append((kv, ki, "C0"))
            else:
                log(f"  {loc}: không có KGB → chỉ vẽ FAIL")

            sheets = fail_groups[loc]
            for sheet, suffix in sheets:
                fv, fi = load_iv(fail_xl, sheet)
                lab = f"FAIL ({fail_label})" if len(sheets) == 1 and not suffix \
                    else f"FAIL [sheet {sheet}]"
                if loc in align and kgb_ref is not None:
                    a, b = fit_align(kv, ki, fv, fi)
                    fv = a * fv + b
                    log(f"  {loc}: aligned V' = {a:.3f}·V {b:+.4f}")
                ax.plot(fv, fi, lw=2, label=lab)
                lines.append((fv, fi, f"C{len(lines) if kgb_ref is not None else len(lines) + 1}"))

            title = f"IV Curve - {loc}"
            if no:
                title += f" (No.{no})"
            if pname:
                title += f" - {pname}"
            if kgb_ref is None:
                title += "  [no KGB]"
            aligned = loc in align and kgb_ref is not None
            ax.set_title(title)
            if aligned:
                fig.text(0.99, 0.01, "* FAIL curve adjusted", ha="right", va="bottom",
                         fontsize=6, color="#999999")
            ax.set_xlabel("Voltage (V)")
            ax.set_ylabel("Current (A)")
            ax.grid(True, alpha=0.3)
            ax.legend()
            ax.ticklabel_format(axis="y", style="sci", scilimits=(0, 0))
            fig.tight_layout()
            fname = safe_filename(f"{loc}_{pname}_IV.png" if pname else f"{loc}_IV.png")
            fig.savefig(os.path.join(out_dir, fname), dpi=200)
            ok += 1
            log(f"Saved: {fname}")
            short = f"{loc} - {pname}" if pname else loc
            overview.append((short + (" [no KGB]" if kgb_ref is None else "") + (" *" if aligned else ""),
                             lines))
        except Exception as e:
            log(f"Skip {loc}: {e}")
        if progress:
            progress(n, len(locs))

    log(f"✔ Xong {ok}/{len(locs)} ảnh → {out_dir}")
    if len(overview) > 1:
        fname = safe_filename(f"00_OVERVIEW_{fail_label}.png")
        save_overview(overview, fail_label, os.path.join(out_dir, fname))
        log(f"✔ Ảnh tổng hợp {len(overview)} pin: {fname}")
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
    cfg_var = tk.StringVar(value=default_config_path())
    pin_var = tk.StringVar()
    align_var = tk.StringVar()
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

    ttk.Label(frm, text="File Config pin:").grid(row=2, column=0, sticky="w", pady=4)
    ttk.Entry(frm, textvariable=cfg_var).grid(row=2, column=1, sticky="ew", padx=6)
    ttk.Button(frm, text="Browse...", command=lambda: browse(cfg_var, "Chọn file config")
               ).grid(row=2, column=2)

    ttk.Label(frm, text="Pin (tùy chọn):").grid(row=3, column=0, sticky="w", pady=4)
    ttk.Entry(frm, textvariable=pin_var, width=12).grid(row=3, column=1, sticky="w", padx=6)
    ttk.Label(frm, text="Location / No / Pin name — để trống = plot tất cả pin FAIL có đo",
              foreground="gray").grid(row=3, column=1, sticky="w", padx=(110, 0))

    btns = ttk.Frame(frm)
    ttk.Label(frm, text="Pin căn chỉnh:").grid(row=4, column=0, sticky="w", pady=4)
    ttk.Entry(frm, textvariable=align_var).grid(row=4, column=1, sticky="ew", padx=6)
    ttk.Label(frm, text="(tùy chọn) vd: A7, A18, A24, AA11",
              foreground="gray").grid(row=4, column=2, sticky="w")

    btns.grid(row=5, column=0, columnspan=3, sticky="w", pady=8)
    run_btn = ttk.Button(btns, text="▶ Run")
    run_btn.pack(side="left")
    open_btn = ttk.Button(btns, text="Mở folder ảnh", state="disabled")
    open_btn.pack(side="left", padx=6)

    pbar = ttk.Progressbar(frm, mode="determinate")
    pbar.grid(row=6, column=0, columnspan=3, sticky="ew")

    logbox = tk.Text(frm, height=14, wrap="word")
    logbox.grid(row=7, column=0, columnspan=3, sticky="nsew", pady=(8, 0))
    frm.rowconfigure(7, weight=1)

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

    def worker(kgb, fail, pin, cfg, align):
        out = None
        try:
            out = compare(kgb, fail, pin or None, config_file=cfg or None, log=log, align_pins=align,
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
        cfg = cfg_var.get().strip()
        if cfg and not os.path.isfile(cfg):
            messagebox.showerror("Lỗi", f"Không tìm thấy file config:\n{cfg}")
            return
        logbox.delete("1.0", "end")
        pbar["value"] = 0
        run_btn["state"] = "disabled"
        open_btn["state"] = "disabled"
        threading.Thread(target=worker, args=(kgb, fail, pin_var.get().strip(), cfg,
                                                 align_var.get().strip()),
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
        pin = sys.argv[3] if len(sys.argv) > 3 and sys.argv[3] not in ("", "-") else None
        cfg = sys.argv[4] if len(sys.argv) > 4 else default_config_path()
        align = sys.argv[5] if len(sys.argv) > 5 else None
        compare(sys.argv[1], sys.argv[2], pin, config_file=cfg, align_pins=align)
    else:
        run_gui()
