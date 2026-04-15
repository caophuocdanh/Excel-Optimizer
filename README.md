# 🌀 EXCEL OPTIMIZER PRO v1
**"Buồn buồn ngồi code app chơi, ai ngờ code chạy mừng ơi là mừng."**

Một ứng dụng desktop tối giản, hiệu suất cao giúp tối ưu hóa dung lượng file Excel (.xlsx) bằng cách loại bỏ các hàng trống (empty rows), định dạng thừa và các cấu trúc XML rác phát sinh trong quá trình làm việc.

---

## 🛠 Tính năng nổi bật
* **Siêu nhẹ & Tối giản:** Giao diện Trắng - Đen (Minimalist) tinh tế, không màu mè.
* **Xử lý đa luồng (Multi-threading):** Tối ưu 4 file cùng lúc mà không gây treo ứng dụng.
* **An toàn dữ liệu:** Tối ưu hóa trực tiếp trên cấu trúc XML của file, đảm bảo không làm mất dữ liệu gốc (tạo file mới với hậu tố `_optimized`).
* **Theo dõi thời gian thực:** Trạng thái xử lý được cập nhật ngay trên danh sách file.
* **Portable:** Có thể đóng gói thành một file `.exe` duy nhất, mang đi mọi nơi mà không cần cài đặt Python.

---

## 📖 Cách sử dụng
1.  **ADD FILES:** Chọn một hoặc nhiều file `.xlsx` cần tối ưu.
2.  **RUN PROCESS:** Bắt đầu quá trình tối ưu hóa. Các luồng xử lý sẽ làm việc song song.
3.  **Kết quả:** File đã tối ưu sẽ xuất hiện cùng thư mục với file gốc dưới tên `[Tên_file]_optimized.xlsx`.
4.  **CLEAR:** Xóa danh sách chờ để thực hiện đợt tối ưu mới.

---

## 📝 Cơ chế xử lý (Technical logic)
Ứng dụng thực hiện tối ưu hóa qua 4 bước kỹ thuật:
1.  **Unzip:** Giải nén file `.xlsx` (bản chất là một file ZIP) vào thư mục tạm.
2.  **XML Clean:** Sử dụng `Regex` để quét các file `worksheets/*.xml`, loại bỏ các thẻ `<row>` có định dạng rác (`s="1" customFormat="1"`) hoặc các hàng không chứa dữ liệu thực tế.
3.  **Rebuild:** Đóng gói lại các file XML đã sạch vào cấu trúc ZIP tiêu chuẩn của Excel.
4.  **Cleanup:** Xóa toàn bộ dấu vết thư mục tạm sau khi hoàn tất.

---

## 👤 Tác giả
* **DanhIT** - *Initial work* - [Buồn buồn ngồi code app chơi]

---
*Lưu ý: Luôn sao lưu dữ liệu trước khi thực hiện các thao tác tối ưu hóa hàng loạt.*