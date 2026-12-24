# IV Curve Compare

So sánh IV curve giữa unit Good (KGB) và unit FAIL. Mỗi sheet Excel là 1 pin, gồm 2 cột `CH1 Voltage` và `CH1 Current`.
Tool chỉ plot các pin mà file FAIL có đo. Tên pin được so khớp không phân biệt hoa/thường.
Ảnh được lưu vào folder `<tên file FAIL>_IV` nằm cạnh file FAIL, tên ảnh dạng `<Location>_<Pin name>_IV.png`.

### File config `IV_curve_config.xlsx`

Gồm 3 cột `No | Location | Pin name`.

- Sheet được đặt tên theo số No (ví dụ `73`, `74`) sẽ được đổi sang Location (`K9`, `L9`) theo config.
- Pin name được ghi lên tiêu đề ảnh.
- Sheet có hậu tố, ví dụ `74-KGB` hoặc `AA15 (retest)`, được tính là cùng pin và vẽ chung 1 ảnh.
- Pin nguồn mà file KGB không đo (D1, D30, L9, T3, U10) sẽ dùng KGB của pin cùng net. Ví dụ U10 dùng KGB của U9 (VDD_BUCK0).

## Chạy từ source

```bash
pip install -r requirements.txt
python iv_curve_compare.py                       # mở giao diện
python iv_curve_compare.py KGB.xlsx FAIL.xlsx    # chạy dòng lệnh
```

## Build app (.exe cho Windows, .dmg cho macOS) bằng GitHub Actions

Workflow nằm ở `.github/workflows/build.yml`. Có 2 cách chạy:

- **Build thủ công:** vào tab **Actions**, chọn **Build apps**, bấm **Run workflow**. Khi chạy xong, tải file ở mục **Artifacts** cuối trang của lần chạy đó.
- **Build kèm Release:** tạo tag rồi push, ví dụ:
  ```bash
  git tag v1.0.0
  git push origin v1.0.0
  ```
  File `.exe` và `.dmg` sẽ được đính kèm vào trang **Releases**.

File `KGB-86PIN-IV-CURVE.xlsx` được đóng gói sẵn trong app làm KGB mặc định.
Nếu đặt một file KGB cùng tên cạnh app thì app sẽ ưu tiên dùng file đó.

## Lưu ý khi mở app lần đầu

App chưa được ký (code signing), nên lần đầu mở hệ điều hành sẽ cảnh báo:

- **macOS:** chuột phải vào app, chọn **Open**, rồi bấm **Open** lần nữa. Nếu vẫn bị chặn, chạy lệnh:
  `xattr -cr "/Applications/IV Curve Compare.app"`
- **Windows:** nếu SmartScreen hiện cảnh báo, bấm **More info**, rồi **Run anyway**.
