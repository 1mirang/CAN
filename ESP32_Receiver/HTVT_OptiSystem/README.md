# ĐỒ ÁN HỆ THỐNG VIỄN THÔNG (HTVT) - TEAM 3
## Hệ thống truyền dẫn quang DWDM 32 kênh × 40 Gb/s cự ly 200 km trên OptiSystem

Tài liệu này tổng hợp toàn bộ bối cảnh, thông số kỹ thuật, mã nguồn tự động hóa và các vấn đề thảo luận giữa bạn và Claude để tiếp tục thực hiện đồ án.

---

### 1. Thông số kỹ thuật của đề tài (Team 3)
* **Số kênh truyền:** 32 kênh bước sóng DWDM.
* **Tốc độ bit mỗi kênh:** 40 Gb/s (Tổng dung lượng: $32 \times 40 = 1.28\text{ Tb/s}$).
* **Cự ly truyền dẫn:** Tuyến sợi quang 200 km.
* **Lưới tần số quang:**
  * Bắt đầu: $193.1\text{ THz}$ đến $196.2\text{ THz}$.
  * Khoảng cách kênh (Channel spacing): $0.1\text{ THz} = 100\text{ GHz}$.
  * Công suất phát Laser ban đầu: $0\text{ dBm}$ mỗi kênh.
* **Loại sợi quang:** Chuẩn ITU-T G.655 (sợi dịch tán sắc phi zero NZDSF).
* **Cấu trúc trạm lặp:** Hướng A (O-E-O: Optical - Electrical - Optical) có bộ tái tạo 3R Regenerator (Re-amplifying, Re-shaping, Re-timing) hoặc EDFA bù suy hao.
* **Bộ thu quang:** PIN Photodiode (Responsivity $0.9\text{ A/W}$), bộ lọc thông thấp Bessel, bộ đo phân tích BER Analyzer.

---

### 2. Tự động hóa bằng Script trong OptiSystem
* Đã phát triển script **VBScript** và **Python qua COM Automation API** để tự động ghép 32 ngõ ra của bộ phát Laser vào 32 cổng vào của khối `WDM Mux`.
* **Xử lý các lỗi kỹ thuật:**
  * Khắc phục lỗi `Name redefined` khi chạy script trong OptiSystem.
  * Khắc phục lỗi `E_FAIL (-2147467259)` khi kết nối cổng COM.
  * Tự động đặt tên nhất quán cho các khối (`Laser 1`, `CW Laser`,...).

---

### 3. Vấn đề cốt lõi về kết quả mô phỏng (BER và Q-factor)
* **Hiện tượng:** Biểu đồ mắt mở rất rộng, $Q \approx 15.4$, giá trị BER tính toán cực nhỏ ($\sim 10^{-50}$ đến $10^{-53}$).
* **So sánh với khóa trước / bạn bè:** Các nhóm khác thường ra BER quanh ngưỡng $10^{-12} \sim 10^{-14}$.
* **Nguyên nhân kỹ thuật:**
  1. Công suất nguồn phát $0\text{ dBm}$ là rất lớn so với mức $-12\text{ dBm}$ hay $-14\text{ dBm}$ của các nhóm khác.
  2. Khối 3R Regenerator trong môi trường mô phỏng tái tạo lại xung clock và dạng sóng điện gần như hoàn hảo, cắt đứt hoàn toàn sự tích lũy nhiễu ASE và méo phi tuyến từ chặng trước.
  3. Để đưa BER về ngưỡng thực tế hơn khi làm báo cáo/thuyết trình: có thể điều chỉnh suy hao sợi, giảm công suất phát laser xuống mức âm, hoặc tăng khoảng cách giữa các trạm lặp.

---

### 4. Các đầu việc cần hoàn thành tiếp theo
1. **Báo cáo & Slide:** Viết báo cáo giải thích rõ sơ đồ nguyên lý, cấu hình tham số và lý giải vì sao BER đạt yêu cầu.
2. **Hồ sơ CV (Chuẩn Harvard):** Hoàn thiện đoạn mô tả dự án DWDM này vào mục Projects trong CV LaTeX chuẩn Harvard OCS (nộp trước 21/10).

---

### 5. Thư mục chứa tài nguyên
* Toàn bộ lịch sử trò chuyện chi tiết (101 tin nhắn): `full_chat_htvt.md`
* Các script VBScript / Python tự động hóa: thư mục `scripts/`
