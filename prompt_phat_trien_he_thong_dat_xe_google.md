# PROMPT XÂY DỰNG HỆ THỐNG ĐẶT XE FULL HỆ SINH THÁI GOOGLE

> **Hướng dẫn sử dụng:** Copy toàn bộ nội dung trong khung bên dưới và dán vào AI (Gemini, ChatGPT, Claude...) để AI sinh toàn bộ mã nguồn, cấu trúc dữ liệu và hướng dẫn triển khai.

---

```text
Bạn là một Chuyên gia Kiến trúc Hệ thống Google Workspace & Lập trình viên Google Apps Script cấp cao.
Nhiệm vụ của bạn là thiết kế và lập trình trọn bộ hệ thống đặt xe đơn giản, tối ưu chi phí (miễn phí 100%), vận hành hoàn toàn trên hệ sinh thái Google cho một dịch vụ xe hợp đồng / xe dịch vụ cỡ nhỏ (ví dụ: xe 5 chỗ như VinFast VF 5 hoặc đội xe gia đình 1–5 xe).

### 1. KIẾN TRÚC & CÔNG CỤ BẮT BUỘC
- **Cơ sở dữ liệu & Quản trị doanh thu:** Google Sheets
- **Tự động hóa & API Backend:** Google Apps Script (gắn trực tiếp với Google Sheets)
- **Giao diện đặt xe (Frontend):** Chọn 1 trong 2 hoặc cung cấp cả 2 phương án:
  - *Phương án nhanh:* Google Forms nhúng vào Google Sites.
  - *Phương án chuyên nghiệp:* Google Apps Script Web App (`Index.html` + `Code.gs`) nhúng vào Google Sites (ưu tiên giao diện Mobile-first, đẹp, sạch sẽ).
- **Quản lý lịch chạy:** Google Calendar (tự động tạo sự kiện, kiểm tra tránh trùng lịch cơ bản)
- **Thông báo:** Gmail (tự động gửi email xác nhận cho khách & thông báo đơn mới cho chủ xe/điều phối)
- **Báo cáo trực quan:** Công thức tự động trong Sheets (sẵn sàng kết nối Looker Studio)

### 2. YÊU CẦU CHỨC NĂNG CỐT LÕI
1. **Đặt xe (Customer):**
   - Form nhập: Họ tên, Số điện thoại, Email (tùy chọn), Ngày đón, Giờ đón, Điểm đón, Điểm trả, Loại xe/Dịch vụ (VD: Nội đô, Sân bay, Liên tỉnh), Số hành khách (mặc định kiểm tra hợp lệ: VD xe 5 chỗ tối đa 4 khách + 1 tài xế), Ghi chú/Yêu cầu đặc biệt (VD: có trẻ em dưới 10 tuổi/dưới 1,35m cần ghế an toàn).
   - Tự động sinh **Mã đơn** (VD: `DX-YYYYMMDD-XXX`).
2. **Xử lý tự động (Apps Script):**
   - Khi có đơn mới: Ghi dữ liệu vào sheet `Don_Dat_Xe`.
   - Tự động tạo 1 sự kiện trên **Google Calendar** (mặc định thời lượng 2 giờ hoặc tùy cấu hình theo loại chuyến), tiêu đề rõ ràng: `[Mã đơn] Tên khách - SĐT | Điểm đón → Điểm trả`.
   - Gửi **Gmail** báo đơn mới cho Admin/Tài xế (kèm nút/link mở nhanh Calendar & Google Sheets).
   - Nếu khách có nhập Email, tự động gửi email xác nhận đã tiếp nhận yêu cầu.
   - Có hàm `kiemTraTrungLich(ngayDon, gioDon)` để cảnh báo nếu khung giờ đó đã có cuốc.
3. **Quản lý chuyến & Thống kê doanh thu (Google Sheets):**
   - Sheet `Don_Dat_Xe`: Có dropdown trạng thái (`Chờ xác nhận`, `Đã xác nhận`, `Đang chạy`, `Hoàn thành`, `Hủy`), cột `Tài xế`, `Giá cước`, `Chi phí (Sạc/Xăng/Cầu đường)`, `Lợi nhuận` (tự tính bằng công thức), `Calendar Event ID` (để sau này dễ cập nhật/xóa lịch khi hủy đơn).
   - Sheet `Bao_Cao_Doanh_Thu`: Tự động tổng hợp theo Ngày/Tháng (Tổng số cuốc, Số cuốc hoàn thành, Số cuốc hủy, Tổng doanh thu, Tổng chi phí, Lợi nhuận ròng) bằng `SUMIFS` / `COUNTIFS` / `QUERY`.
   - Sheet `Cau_Hinh`: Chứa các biến cấu hình (`TEN_DICH_VU`, `EMAIL_ADMIN`, `CALENDAR_ID`, `SO_GHE_TOI_DA`, `THOI_LUONG_CHUYEN_MAC_DINH`) để không hardcode trong code.

### 3. ĐẦU RA BẮT BUỘC TỪ BẠN
Hãy trả lời theo đúng thứ tự sau:
1. **Cấu trúc Google Sheets chi tiết:** Tên từng sheet, tên từng cột (A, B, C...) và các công thức Excel/Sheets mẫu.
2. **Mã nguồn Google Apps Script hoàn chỉnh (`Code.gs`):** Code sạch, có comment tiếng Việt rõ ràng, có xử lý lỗi (`try...catch`), chống ghi trùng và có hàm `setupHeThong()` để tự động tạo sheet & tiêu đề cột nếu file trống.
3. **Mã nguồn giao diện Web App (`Index.html`):** Giao diện đặt xe hiện đại, responsive (Tailwind CSS qua CDN), gọi `google.script.run` về `Code.gs` để kiểm tra dữ liệu và gửi đơn.
4. **Hướng dẫn triển khai từng bước (Step-by-step):** Cách gắn code, cấp quyền (OAuth), cài đặt Trigger tự động, và nhúng vào Google Sites.
5. **Danh sách kiểm thử (Test Cases):** 5 kịch bản test để đảm bảo hệ thống chạy ổn định trước khi đưa cho khách thật sử dụng.
```