"""
Điền data IV curve (format máy đo site mình: mỗi sheet 1 pin, 100 điểm) vào các dòng
'KBB -<pin>' của template A0 (.xlsm), giữ nguyên dòng KGB của A0, 86 biểu đồ và macro.

Usage:
    python rma_to_a0.py TEMPLATE.xlsm RMA.xlsx [OUTPUT.xlsm] [CONFIG.xlsx] [--all-charts]
    python rma_to_a0.py --make-kgb TEMPLATE.xlsm KGB.xlsx [OUTPUT.xlsm] [CONFIG.xlsx]

    OUTPUT bỏ trống = tự đặt tên, lưu cạnh file RMA, không ghi đè file có sẵn:
      template 'A0 template - KGB HPH.xlsm' -> 'A0 HPH - <tên RMA>.xlsm'
      template khác (vd bản gốc ZJ)          -> 'A0 - <tên RMA>.xlsm'
      --make-kgb                             -> 'A0 template - KGB HPH.xlsm' 
        (tạo template mới: dòng KGB = KGB site mình, dòng KBB để trống)

- Setup A0 đo qua điện trở nối tiếp 1 kΩ (kiểm chứng: KGB site mình quy đổi khớp KGB A0
  ~1% trung vị). Site mình đo trực tiếp, giới hạn dòng 10 mA. Vì vậy data được quy đổi:
      V_A0 = V_đo + I × 1000 Ω
- Dòng V của template (50 điểm, -Vmax..+Vmax) được giữ nguyên; dòng điện của RMA được
  nội suy tuyến tính theo V_A0 tại đúng 50 mức điện áp đó.
- Điểm điện áp nằm ngoài vùng RMA đo được (vd phía âm bị giới hạn dòng -10 mA) để trống.
- File template gốc không bị sửa; kết quả ghi ra file mới.
- RMA chỉ đo vài pin (vd 5-6 pin chính): sheet Chart chỉ giữ biểu đồ của các pin đó (dồn lên
  đầu), ảnh tổng hợp cũng chỉ gồm các pin đó. Thêm --all-charts để giữ đủ 86 biểu đồ.
"""
import os
import re
import sys
import zipfile

import numpy as np
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

import pandas as pd
from iv_curve_compare import (PinConfig, group_sheets, load_iv, default_config_path, norm,
                              save_overview, safe_filename)

KBB_SHEET_XML = "xl/worksheets/sheet1.xml"
FIRST_COL, N_POINTS = 2, 50          # B..AY
EDGE_TOL = 0.02                      # cho phép lệch 2% dải quét ở 2 đầu
SERIES_R = 1000.0                    # điện trở nối tiếp của setup A0 (Ω)


def resample(v_meas, i_meas, v_target):
    """Nội suy I theo V đo được; ngoài vùng đo → None."""
    df = pd.DataFrame({"v": v_meas, "i": i_meas}).groupby("v", as_index=False).mean()
    v, i = df["v"].to_numpy(), df["i"].to_numpy()
    span = (max(v_target) - min(v_target)) or 1.0
    out = []
    for x in v_target:
        if x < v[0] - EDGE_TOL * span or x > v[-1] + EDGE_TOL * span:
            out.append(None)
        else:
            out.append(float(np.interp(x, v, i)))
    return out


def read_template_blocks(template):
    """[(kbb_row, location, [50 điện áp]), ...] theo sheet KBB."""
    wb = load_workbook(template, read_only=True, data_only=True)
    ws = wb["KBB"]
    rows = {r[0].row: [c.value for c in r] for r in ws.iter_rows(min_row=1, max_col=FIRST_COL + N_POINTS - 1)
            if r and r[0].row is not None}
    blocks = []
    for r, vals in rows.items():
        label = str(vals[0] or "")
        if label.strip().upper().startswith("KBB"):
            loc = norm(re.sub(r"^\s*KBB\s*-?\s*", "", label, flags=re.I))
            vrow = rows.get(r - 2, [])
            if not vrow or str(vrow[0]).strip().upper() != "V":
                raise ValueError(f"Dòng {r}: không thấy dòng V ở trên ({label})")
            blocks.append((r, loc, [float(x) for x in vrow[1:FIRST_COL + N_POINTS - 1]]))
    wb.close()
    return blocks


def fmt(x):
    return repr(float(x))


def patch_sheet(xml, row_values):
    """Thay giá trị các ô B..AY của từng dòng KBB, giữ style."""
    for r, vals in row_values.items():
        for k, val in enumerate(vals):
            ref = f"{get_column_letter(FIRST_COL + k)}{r}"
            pat = re.compile(rf'<c r="{ref}"(?P<attrs>[^>]*?)(?:/>|>.*?</c>)', re.S)
            m = pat.search(xml)
            if not m:
                raise ValueError(f"Không tìm thấy ô {ref} trong sheet KBB")
            style = re.search(r'\ss="\d+"', m.group("attrs"))
            s = style.group(0) if style else ""
            new = f'<c r="{ref}"{s}><v>{fmt(val)}</v></c>' if val is not None else f'<c r="{ref}"{s}/>'
            xml = xml[:m.start()] + new + xml[m.end():]
    return xml


def patch_chart(xml, row_values):
    """Cập nhật dữ liệu cache của chart (để xem trước/Preview cũng thấy data mới)."""
    def repl(m):
        r = int(m.group(1))
        if r not in row_values:
            return m.group(0)
        fmt_code = re.search(r"<c:formatCode>.*?</c:formatCode>", m.group(0))
        pts = "".join(f'<c:pt idx="{k}"><c:v>{fmt(v)}</c:v></c:pt>'
                      for k, v in enumerate(row_values[r]) if v is not None)
        return (f"<c:f>KBB!$B${r}:$AY${r}</c:f><c:numCache>{fmt_code.group(0) if fmt_code else ''}"
                f'<c:ptCount val="{N_POINTS}"/>{pts}</c:numCache>')
    return re.sub(r"<c:f>KBB!\$B\$(\d+):\$AY\$\1</c:f><c:numCache>.*?</c:numCache>", repl, xml, flags=re.S)


ANCHOR_RE = re.compile(r"<xdr:twoCellAnchor\b.*?</xdr:twoCellAnchor>", re.S)
POS_RE = re.compile(r"<xdr:from>.*?</xdr:to>", re.S)


def compact_chart_sheet(zin, keep_rows, all_rows):
    """Sheet Chart chỉ giữ biểu đồ của các pin có đo (KBB row ∈ keep_rows), dồn lên đầu lưới.
    Trả về {file: xml mới} và tập file chart bị bỏ. Macro VBA không bị ảnh hưởng
    (nó xoá hết chart rồi vẽ lại 86 cái khi bấm nút)."""
    names = set(zin.namelist())
    changed, dropped = {}, set()
    for dname in sorted(n for n in names if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n)):
        rels_name = dname.replace("drawings/", "drawings/_rels/") + ".rels"
        if rels_name not in names:
            continue
        rels = zin.read(rels_name).decode("utf-8")
        targets = dict(re.findall(r'Id="(\w+)"[^>]*?Target="\.\./charts/(chart\d+\.xml)"', rels))
        xml = zin.read(dname).decode("utf-8")
        anchors = ANCHOR_RE.findall(xml)
        info = []  # (anchor, rId, kbb_row) cho các anchor là chart dữ liệu KBB
        for a in anchors:
            rid = re.search(r'<c:chart\b[^>]*r:id="(\w+)"', a)
            if not rid or rid.group(1) not in targets:
                continue
            cxml = zin.read("xl/charts/" + targets[rid.group(1)]).decode("utf-8")
            rows = {int(r) for r in re.findall(r"KBB!\$B\$(\d+):\$AY\$\1", cxml)} & all_rows
            if rows:
                info.append((a, rid.group(1), rows.pop()))
        if not info:
            continue
        slots = [POS_RE.search(a).group(0) for a, _, _ in info]
        new_xml, k = xml, 0
        for a, rid, row in info:
            if row in keep_rows:
                new_xml = new_xml.replace(a, POS_RE.sub(lambda _: slots[k], a, count=1), 1)
                k += 1
            else:
                new_xml = new_xml.replace(a, "", 1)
                rels = re.sub(rf'<Relationship Id="{rid}"[^>]*/>', "", rels)
                dropped.add("xl/charts/" + targets[rid])
        changed[dname], changed[rels_name] = new_xml, rels
    if dropped:
        for c in list(dropped):  # rels riêng của chart (style/colors) nếu có
            crels = c.replace("charts/", "charts/_rels/") + ".rels"
            if crels in names:
                dropped.add(crels)
                for t in re.findall(r'Target="([^"]+)"', zin.read(crels).decode("utf-8")):
                    dropped.add(os.path.normpath(os.path.join("xl/charts", t)).replace(os.sep, "/"))
        ct = zin.read("[Content_Types].xml").decode("utf-8")
        for f in dropped:
            ct = re.sub(rf'<Override PartName="/{re.escape(f)}"[^>]*/>', "", ct)
        changed["[Content_Types].xml"] = ct
    return changed, dropped


def convert(template, rma_file, output, config_file=None, series_r=SERIES_R, log=print,
            all_charts=False):
    """Trả về danh sách Location đã điền. RMA chỉ đo vài pin → sheet Chart chỉ giữ chart
    của các pin đó (all_charts=True để giữ đủ 86)."""
    cfg = PinConfig(config_file)
    xl = pd.ExcelFile(rma_file)
    if {"KBB", "KGB"} <= set(xl.sheet_names):
        raise ValueError(f"'{os.path.basename(rma_file)}' là file A0 đã chuyển đổi, không phải file đo gốc. "
                         "Hãy chọn file đo (.xlsx, mỗi sheet 1 pin).")
    groups, unknown = group_sheets(xl.sheet_names, cfg)
    if unknown:
        log(f"⚠ Sheet không nhận ra pin (bỏ qua): {', '.join(unknown)}")
    if not groups:
        raise ValueError(f"Không nhận ra pin nào trong '{os.path.basename(rma_file)}' "
                         f"(sheet: {', '.join(map(str, xl.sheet_names[:8]))}...)")

    blocks = read_template_blocks(template)
    row_values, missing, partial = {}, [], []
    for r, loc, vgrid in blocks:
        if loc not in groups:
            missing.append(loc)
            row_values[r] = [None] * len(vgrid)  # xoá data cũ của template
            continue
        sheets = sorted(groups[loc], key=lambda x: x[1] != "")
        v, i = load_iv(xl, sheets[0][0])
        vals = resample(v + i * series_r, i, vgrid)
        row_values[r] = vals
        blank = sum(x is None for x in vals)
        if blank:
            partial.append(f"{loc}({blank})")

    filled = [loc for _, loc, _ in blocks if loc not in missing]
    compact = bool(missing) and not all_charts
    with zipfile.ZipFile(template) as zin, zipfile.ZipFile(output, "w") as zout:
        changed, dropped = ({}, set())
        if compact:
            keep_rows = {r for r, loc, _ in blocks if loc not in missing}
            changed, dropped = compact_chart_sheet(zin, keep_rows, {r for r, _, _ in blocks})
        for item in zin.infolist():
            if item.filename in dropped:
                continue
            data = zin.read(item.filename)
            if item.filename in changed:
                data = changed[item.filename].encode("utf-8")
            elif item.filename == KBB_SHEET_XML:
                data = patch_sheet(data.decode("utf-8"), row_values).encode("utf-8")
            elif item.filename.startswith("xl/charts/chart") and item.filename.endswith(".xml"):
                data = patch_chart(data.decode("utf-8"), row_values).encode("utf-8")
            zout.writestr(item, data)

    log(f"✔ Điền {len(filled)}/{len(blocks)} pin vào sheet KBB → {output}")
    if compact:
        log(f"ℹ Chỉ đo {len(filled)} pin → sheet Chart chỉ giữ {len(filled)} biểu đồ: {', '.join(filled)} "
            "(bấm nút vẽ lại trong file để ra đủ 86)")
    elif missing:
        log(f"⚠ RMA không có pin (để trống dòng KBB): {', '.join(missing)}")
    if partial:
        log(f"ℹ Pin có điểm để trống do ngoài vùng đo (số điểm trống): {', '.join(partial)}")
    return filled


KGB_SHEET_XML = "xl/worksheets/sheet2.xml"
# Pin giữ nguyên KGB của template gốc (ZJ) thay vì lấy từ file KGB site mình.
# M14 trước đây nằm ở đây; từ 26/12/2026 đã ghi thẳng KGB-M14 của ZJ vào KGB-86PIN-IV-CURVE.xlsx.
KEEP_TEMPLATE_KGB = ()


def read_sheet_rows(path, sheet):
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet]
    rows = {r[0].row: [c.value for c in r] for r in ws.iter_rows(max_col=FIRST_COL + N_POINTS - 1)
            if r and r[0].row is not None}
    wb.close()
    return rows


def build_kgb_template(template, kgb_file, output, config_file=None, series_r=SERIES_R, log=print,
                       keep_template=KEEP_TEMPLATE_KGB):
    """Tạo template A0 mới: dòng KGB = KGB site mình (quy đổi 1 kΩ), dòng KBB để trống.
    Pin KGB không đo (vd U10) dùng KGB của pin cùng tên net (vd U9)."""
    cfg = PinConfig(config_file)
    xl = pd.ExcelFile(kgb_file)
    groups, _ = group_sheets(xl.sheet_names, cfg)
    cache = {}

    def kgb_curve(loc, vgrid):
        src, note = loc, ""
        if src not in groups:
            name = cfg.name(loc)
            src = next((l for l in groups if name and cfg.name(l) == name), None)
            if src is None:
                return None, ""
            note = src
        if src not in cache:
            sheets = sorted(groups[src], key=lambda x: x[1] != "")
            cache[src] = load_iv(xl, sheets[0][0])
        v, i = cache[src]
        return resample(v + i * series_r, i, vgrid), note

    # Sheet KBB: dòng KGB (ngay trên dòng KBB) + xoá dòng KBB
    kbb_vals, missing, twins = {}, [], []
    keep = {norm(p) for p in keep_template}
    for r, loc, vgrid in read_template_blocks(template):
        if loc in keep:  # giữ dòng KGB của template, chỉ xoá dòng KBB
            kbb_vals[r] = [None] * len(vgrid)
            continue
        vals, twin = kgb_curve(loc, vgrid)
        if vals is None:
            missing.append(loc)
        if twin:
            twins.append(f"{loc}←{twin}")
        kbb_vals[r - 1] = vals if vals is not None else [None] * len(vgrid)
        kbb_vals[r] = [None] * len(vgrid)

    # Sheet KGB: block Index / V1 / KGB-<pin> / Ohm
    kgb_vals = {}
    rows = read_sheet_rows(template, "KGB")
    for r, row in rows.items():
        label = str(row[0] or "").strip()
        if not label.upper().startswith("KGB"):
            continue
        loc = norm(re.sub(r"^\s*KGB\s*-?\s*", "", label, flags=re.I))
        if loc in keep:
            continue
        vgrid = [float(x) for x in rows[r - 1][1:]]
        vals, _ = kgb_curve(loc, vgrid)
        vals = vals if vals is not None else [None] * len(vgrid)
        kgb_vals[r] = vals
        if r + 1 in rows and str(rows[r + 1][0] or "").strip().lower() == "ohm":
            kgb_vals[r + 1] = [v / i if (i not in (None, 0)) else None for v, i in zip(vgrid, vals)]

    with zipfile.ZipFile(template) as zin, zipfile.ZipFile(output, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == KBB_SHEET_XML:
                data = patch_sheet(data.decode("utf-8"), kbb_vals).encode("utf-8")
            elif item.filename == KGB_SHEET_XML:
                data = patch_sheet(data.decode("utf-8"), kgb_vals).encode("utf-8")
            elif item.filename.startswith("xl/charts/chart") and item.filename.endswith(".xml"):
                data = patch_chart(data.decode("utf-8"), kbb_vals).encode("utf-8")
            zout.writestr(item, data)

    log(f"✔ Template KGB mới → {output}")
    if keep:
        log(f"ℹ Giữ KGB của template gốc (ZJ) cho: {', '.join(sorted(keep))}")
    if twins:
        log(f"ℹ Pin dùng KGB của pin cùng net: {', '.join(twins)}")
    if missing:
        log(f"⚠ Không có KGB (để trống): {', '.join(missing)}")
    return output


def overview_from_a0(xlsm, out_png=None, config_file=None, log=print, only=None):
    """Ghép biểu đồ KGB vs KBB trong sheet KBB của file A0 thành 1 ảnh.
    only = danh sách Location cần ghép (vd chỉ các pin con Fail có đo)."""
    only = {norm(x) for x in only} if only else None
    cfg = PinConfig(config_file)
    wb = load_workbook(xlsm, read_only=True, data_only=True)
    ws = wb["KBB"]
    rows = {r[0].row: [c.value for c in r] for r in ws.iter_rows(max_col=FIRST_COL + N_POINTS - 1)
            if r and r[0].row is not None}
    wb.close()
    items = []
    for r, vals in sorted(rows.items()):
        label = str(vals[0] or "")
        if not label.strip().upper().startswith("KBB"):
            continue
        loc = norm(re.sub(r"^\s*KBB\s*-?\s*", "", label, flags=re.I))
        if only is not None and loc not in only:
            continue
        v = rows[r - 2][1:]
        lines = []
        for data, color in ((rows[r - 1][1:], "C0"), (vals[1:], "C1")):
            pts = [(x, y) for x, y in zip(v, data) if x is not None and y is not None]
            if pts:
                lines.append(([p[0] for p in pts], [p[1] for p in pts], color))
        name = cfg.name(loc)
        items.append((f"{loc} - {name}" if name else loc, lines))
    base = os.path.splitext(os.path.basename(xlsm))[0]
    out_png = out_png or os.path.join(os.path.dirname(os.path.abspath(xlsm)),
                                      safe_filename(f"00_OVERVIEW_{base}.png"))
    save_overview(items, base, out_png, ncols=4 if len(items) <= 12 else 8)
    log(f"✔ Ảnh tổng hợp {len(items)} pin → {out_png}")
    return out_png


SITE = "HPH"  # site của mình, dùng đặt tên template KGB


def unique_path(path):
    """Không ghi đè file có sẵn: thêm (2), (3)... nếu trùng tên."""
    base, ext = os.path.splitext(path)
    n = 2
    while os.path.exists(path):
        path = f"{base} ({n}){ext}"
        n += 1
    return path


def auto_output(template, rma):
    """'A0 template - KGB HPH.xlsm' + '2 RMA JD0.xlsx' -> 'A0 HPH - 2 RMA JD0.xlsm' (cạnh file RMA)."""
    m = re.search(r"KGB[\s_-]*([A-Za-z0-9]+)", os.path.splitext(os.path.basename(template))[0], re.I)
    prefix = f"A0 {m.group(1)}" if m else "A0"
    name = f"{prefix} - {os.path.splitext(os.path.basename(rma))[0]}.xlsm"
    return unique_path(os.path.join(os.path.dirname(os.path.abspath(rma)), name))


if __name__ == "__main__":
    args = sys.argv[1:]
    if args and args[0] == "--make-kgb":
        # python rma_to_a0.py --make-kgb TEMPLATE.xlsm KGB.xlsx [OUTPUT.xlsm] [CONFIG.xlsx]
        if len(args) < 3:
            print(__doc__)
            sys.exit(1)
        tpl, kgb = args[1], args[2]
        out = args[3] if len(args) > 3 and args[3].lower().endswith(".xlsm") else unique_path(
            os.path.join(os.path.dirname(os.path.abspath(kgb)), f"A0 template - KGB {SITE}.xlsm"))
        cfg = next((a for a in args[3:] if a.lower().endswith(".xlsx")), default_config_path())
        build_kgb_template(tpl, kgb, out, cfg)
        sys.exit(0)
    if len(args) < 2:
        print(__doc__)
        sys.exit(1)
    flags = [a for a in args if a.startswith("--")]
    args = [a for a in args if not a.startswith("--")]
    args += flags  # giữ cờ để kiểm tra bên dưới
    tpl, rma = args[0], args[1]
    out = next((a for a in args[2:] if a.lower().endswith(".xlsm")), None) or auto_output(tpl, rma)
    cfg = next((a for a in args[2:] if a.lower().endswith(".xlsx")), default_config_path())
    filled = convert(tpl, rma, out, cfg, all_charts="--all-charts" in args)
    overview_from_a0(out, config_file=cfg, only=filled)
