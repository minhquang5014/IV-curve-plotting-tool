# A0 IV Curve Compare

Tool nhỏ để so sánh IV curve giữa unit Good (KGB) và unit Fail theo format A0. Kéo thả 2 file vào cửa sổ, bấm **Generate plot**, tool tạo ra file A0 (.xlsm) có biểu đồ KGB vs Fail và một ảnh tổng hợp.

## Cách dùng (`A0-IV-Compare.exe` hoặc `python a0_compare_gui.py`)

Cửa sổ có 2 ô GOOD và FAIL. Kéo thả file vào từng ô, hoặc thả cả 2 file cùng lúc: file .xlsm hoặc file có "KGB" trong tên được nhận là Good. Bấm vào ô để chọn file bằng hộp thoại. Sau đó bấm **Generate plot**.

- **GOOD**: điền sẵn `A0 template - KGB HPH.xlsm`, file này được đóng gói kèm app. Có thể thả file KGB đo gốc (.xlsx); khi đó tool tự tạo template từ `A0完全一致模板*.xlsm`, file này phải nằm cạnh app.
- **FAIL**: file đo gốc (.xlsx, mỗi sheet 1 pin), đủ 86 pin hoặc chỉ vài pin.
- Kết quả là `A0 HPH - <tên file Fail>.xlsm` và ảnh tổng hợp `00_OVERVIEW_…png`, lưu cạnh file Fail và không ghi đè file cũ. Bấm **Mở file** để mở cả hai.
- **File Fail chỉ đo vài pin** (vd 5–6 pin chính): sheet `Chart` chỉ giữ biểu đồ của các pin có đo, dồn lên đầu sheet. Ảnh tổng hợp cũng chỉ gồm các pin đó.

Đặt file `A0 template - KGB HPH.xlsm` hoặc `IV_curve_config.xlsx` cùng tên cạnh app thì app sẽ ưu tiên dùng các file đó thay cho bản đóng gói.

## File trong repo

| File | Vai trò |
|---|---|
| `a0_compare_gui.py` | Cửa sổ kéo thả (app chính) |
| `rma_to_a0.py` | Chuyển data đo sang format A0, tạo template KGB, ghép ảnh tổng hợp |
| `iv_curve_compare.py` | Các hàm dùng chung: đọc config pin, nhận tên sheet, đọc data, vẽ ảnh |
| `A0 template - KGB HPH.xlsm` | Template A0 với dòng KGB là con good HPH |
| `KGB-86PIN-IV-CURVE.xlsx` | Data đo gốc của con good HPH |
| `IV_curve_config.xlsx` | Bảng `No | Location | Pin name` |

### File config `IV_curve_config.xlsx`

- Sheet được đặt tên theo số No (ví dụ `73`, `74`) sẽ được đổi sang Location (`K9`, `L9`) theo config.
- Pin name được ghi lên tiêu đề ảnh tổng hợp.
- Tên sheet được so khớp không phân biệt hoa/thường. Sheet có hậu tố, ví dụ `74-KGB` hoặc `AA15 (retest)`, được tính là cùng pin.
- Pin nguồn mà file KGB không đo (D1, D30, L9, T3, U10) dùng KGB của pin cùng net. Ví dụ U10 dùng KGB của U9 (VDD_BUCK0).

## Dòng lệnh (`rma_to_a0.py`)

```bash
pip install -r requirements.txt
python rma_to_a0.py "A0 template - KGB HPH.xlsm" "<file Fail>.xlsx"                # ra "A0 HPH - <file Fail>.xlsm" + ảnh tổng hợp
python rma_to_a0.py --make-kgb "A0完全一致模板.xlsm" KGB-86PIN-IV-CURVE.xlsx         # tạo lại "A0 template - KGB HPH.xlsm"
```

- Setup A0 đo qua điện trở nối tiếp 1 kΩ, nên data site mình được quy đổi `V_A0 = V_đo + I × 1000 Ω` rồi nội suy về 50 điểm của template.
- Thêm `--all-charts` để giữ đủ 86 biểu đồ khi file Fail chỉ đo vài pin.
- **KGB M14 là data con good của ZJ**, đã ghi thẳng vào sheet `M14` của `KGB-86PIN-IV-CURVE.xlsx` (quy đổi `V = V_A0 − I × 1000 Ω`, có ghi chú ở cột H). Lý do: KGB HPH đo 04/12 có M14 vểnh lên khoảng 8.8×10⁻⁴ A ở 1.2 V, các unit đo 25/12 chỉ khoảng 3×10⁻⁵ A. Khi đo lại M14 cho con good thì thay sheet này rồi tạo lại template.

## Build `.exe` cho Windows bằng GitHub Actions

Workflow nằm ở `.github/workflows/build.yml`.

- **Build thủ công:** vào tab **Actions**, chọn **Build Windows app**, bấm **Run workflow**. Khi chạy xong, tải file ở mục **Artifacts** cuối trang của lần chạy đó.
- **Build kèm Release:** tạo tag rồi push, ví dụ `git tag v1.0.0 && git push origin v1.0.0`. File `.exe` sẽ được đính kèm vào trang **Releases**.

App chưa được ký (code signing). Nếu Windows SmartScreen hiện cảnh báo, bấm **More info**, rồi **Run anyway**.
