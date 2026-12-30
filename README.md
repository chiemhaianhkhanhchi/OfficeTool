# Office Tool — Tiện ích xử lý Word/Excel hàng loạt

Phần mềm PC chạy **offline**, **không cần cài Microsoft Office hay Python**.
Kéo-thả file hoặc cả thư mục, chọn chức năng, bấm **Chạy**. Kết quả nằm trong
thư mục `KetQua_OfficeTool` cạnh file gốc (không ghi đè file gốc).

## Chức năng (bản 1)
1. **Chuyển mã TCVN3 → Unicode** — sửa lỗi font .VnTime/ABC thành Unicode (.doc, .docx)
2. **Căn chuẩn giáo án Văn** — chuyển mã + căn lề, thống nhất font Times New Roman, khổ A4, bỏ dòng trống thừa
3. **Căn chuẩn đề trắc nghiệm Văn** — căn đều phương án A/B/C/D, dồn in tiết kiệm giấy
4. **Giảm dung lượng Word/Excel** — nén lại ảnh nhúng + nén tối đa
5. **Giãn chiều cao dòng Excel** — tự giãn, xử lý được cả ô gộp (hệ số tùy chỉnh)
6. **Đặt / Gỡ mật khẩu bảo vệ Sheet** — làm nhiều sheet cùng lúc
7. **Word: số tự động → thủ công** — chuyển danh sách đánh số tự động thành số gõ cứng
8. **Tìm & thay thế hàng loạt** — trong nhiều file Word/Excel

## Cách lấy file .exe để chạy (không cần cài gì)

1. Tạo tài khoản tại **github.com** (miễn phí) nếu chưa có.
2. Bấm **New repository** → đặt tên `OfficeTool` → **Create repository**.
3. Trong repo mới, bấm **Add file → Upload files**. Kéo **toàn bộ** các file và
   thư mục trong gói này vào (gồm cả thư mục `.github`). Bấm **Commit changes**.
4. Vào tab **Actions**. Chờ vài phút cho mục *Build Windows EXE* chạy xong (dấu ✓ xanh).
5. Bấm vào lần chạy đó, kéo xuống cuối phần **Artifacts**, tải **OfficeTool-Windows**.
   Giải nén ra được **OfficeTool.exe**.
6. Chạy **OfficeTool.exe**. Lần đầu Windows có thể hiện cảnh báo *"unknown publisher"*
   → bấm **More info → Run anyway**.

> Mỗi lần mình cập nhật mã, bạn chỉ cần tải lại file lên là GitHub tự build bản .exe mới.

## Ghi chú kỹ thuật
- Với file `.doc` cũ (Word 2003), phần mềm tự đọc trực tiếp không cần Office. Chuyển
  mã đạt ~99%; một số ít chữ vần mở nhập nhằng (vd. "sè", "cã") có thể cần soát tay —
  đây là giới hạn khi đọc .doc mà không có thông tin font gốc. File `.docx` chuyển sạch hơn.
- "Gỡ mật khẩu Sheet" là gỡ **bảo vệ sheet** (chống sửa ô), không phải mật khẩu mở file.
- Mọi xử lý đều tạo file mới, giữ nguyên bản gốc.

## Build tại máy (tùy chọn, nếu muốn tự tạo .exe)
Cần Python 3.12+:
```
pip install -r requirements.txt pyinstaller
pyinstaller --onefile --windowed --name OfficeTool --collect-all PySide6 --paths . main.py
```
File .exe nằm trong thư mục `dist`.
