# TÀI LIỆU YÊU CẦU HỆ THỐNG & HƯỚNG DẪN TRIỂN KHAI
## Hệ thống Đặt xe đơn giản (Full Hệ sinh thái Google)

---

### PHẦN 1: YÊU CẦU HỆ THỐNG (SRS)

#### 1.1. Mục tiêu
Xây dựng một quy trình đặt xe khép kín, chi phí **0 VNĐ/tháng**, không cần thuê server hay database ngoài, dễ bảo trì trên điện thoại và máy tính cho cá nhân hoặc đội xe nhỏ (1–5 xe).

#### 1.2. Kiến trúc hệ sinh thái Google
| Lớp | Công cụ Google | Chức năng chính |
| :--- | :--- | :--- |
| **Frontend / Portal** | **Google Sites** | Trang chủ giới thiệu dịch vụ, bảng giá tham khảo, nút/khung đặt xe, thông tin liên hệ & chuyển khoản tĩnh. |
| **Form Đặt xe** | **Google Forms** hoặc **Apps Script Web App** | Thu thập thông tin chuyến đi từ khách hàng và gửi thẳng vào backend. |
| **Backend / Automation** | **Google Apps Script** | Xác thực dữ liệu, sinh mã đơn, tạo sự kiện Calendar, gửi email thông báo/xác nhận. |
| **Database & ERP mini** | **Google Sheets** | Lưu trữ đơn hàng, quản lý trạng thái cuốc, tính toán doanh thu – chi phí – lợi nhuận. |
| **Điều phối lịch** | **Google Calendar** | Hiển thị trực quan lịch chạy theo ngày/tuần/tháng, tránh nhận trùng lịch (overbooking). |
| **Báo cáo trực quan** | **Looker Studio** | Kéo dữ liệu từ Google Sheets để tạo biểu đồ doanh thu, tỷ lệ hủy, tuyến phổ biến. |

#### 1.3. Quy định nghiệp vụ & Lưu ý pháp lý vận tải (xe dịch vụ / hợp đồng)
- **Giới hạn số hành khách:** Hệ thống cần kiểm tra số lượng hành khách không vượt quá sức chứa hợp pháp của xe (ví dụ: xe 5 chỗ như VinFast VF 5 chở tối đa **4 hành khách + 1 tài xế = 5 người**, tính cả trẻ em).
- **An toàn trẻ em:** Nên có ô ghi chú/checkbox hỏi khách có trẻ em dưới 10 tuổi và chiều cao dưới 1,35m không để chuẩn bị ghế an toàn phù hợp.
- **Lưu trữ thông tin chuyến đi:** Lưu đầy đủ `Họ tên`, `SĐT`, `Điểm đón`, `Điểm trả`, `Ngày/Giờ` trên Google Sheets giúp dễ dàng đối soát hoặc lập hợp đồng điện tử cho xe hợp đồng khi cần.

---

### PHẦN 2: THIẾT KẾ CƠ SỞ DỮ LIỆU (GOOGLE SHEETS)

Tạo một file Google Sheets tên là **`Quan_Ly_Dat_Xe`** gồm 3 sheet:

#### Sheet 1: `Don_Dat_Xe` (Dữ liệu đơn hàng)
| Cột | Tên trường | Ghi chú / Công thức |
| :--- | :--- | :--- |
| A | `Ma_Don` | Tự sinh: `DX-YYYYMMDD-XXX` |
| B | `Thoi_Gian_Dat` | Timestamp lúc khách gửi đơn |
| C | `Ho_Ten` | Tên khách hàng |
| D | `SDT` | Định dạng Text (giữ số `0` đầu) |
| E | `Email` | Tùy chọn (để gửi xác nhận) |
| F | `Ngay_Don` | `YYYY-MM-DD` |
| G | `Gio_Don` | `HH:mm` |
| H | `Diem_Don` | Địa chỉ đón |
| I | `Diem_Tra` | Địa chỉ trả |
| J | `Loai_Dich_Vu` | Nội đô / Sân bay / Liên tỉnh |
| K | `So_Khach` | Số nguyên (1–4 với xe 5 chỗ) |
| L | `Ghi_Chu` | Hành lý, ghế trẻ em, yêu cầu khác |
| M | `Trang_Thai` | Dropdown: `Chờ xác nhận`, `Đã xác nhận`, `Hoàn thành`, `Hủy` |
| N | `Tai_Xe` | Tên tài xế phụ trách |
| O | `Gia_Cuoc` | Số tiền thu khách (VNĐ) |
| P | `Chi_Phi` | Tiền sạc/xăng, cầu đường, bến bãi (VNĐ) |
| Q | `Loi_Nhuan` | Công thức: `=IF(M2="Hoàn thành", O2-P2, 0)` |
| R | `Calendar_Event_ID` | ID sự kiện trên Google Calendar (để đồng bộ/hủy) |

#### Sheet 2: `Bao_Cao_Doanh_Thu` (Thống kê tự động)
- Tổng số cuốc: `=COUNTA(Don_Dat_Xe!A2:A)`
- Số cuốc hoàn thành: `=COUNTIF(Don_Dat_Xe!M2:M, "Hoàn thành")`
- Tổng doanh thu: `=SUMIF(Don_Dat_Xe!M2:M, "Hoàn thành", Don_Dat_Xe!O2:O)`
- Tổng chi phí: `=SUMIF(Don_Dat_Xe!M2:M, "Hoàn thành", Don_Dat_Xe!P2:P)`
- Lợi nhuận ròng: `=SUM(Don_Dat_Xe!Q2:Q)`
- Có thể dùng `QUERY` hoặc **Pivot Table** để gom nhóm doanh thu theo từng tháng.

#### Sheet 3: `Cau_Hinh` (Cấu hình hệ thống)
| Tham số (Cột A) | Giá trị (Cột B) |
| :--- | :--- |
| `TEN_DICH_VU` | Xe Dịch Vụ / Hợp Đồng [Tên của bạn] |
| `EMAIL_ADMIN` | `youremail@gmail.com` |
| `CALENDAR_ID` | `primary` (hoặc ID lịch riêng "Lịch Chạy Xe") |
| `SO_KHACH_TOI_DA` | `4` |
| `THOI_LUONG_MAC_DINH_PHUT` | `120` |

---

### PHẦN 3: HƯỚNG DẪN TRIỂN KHAI TỪ ĐẦU ĐẾN CUỐI

#### Bước 1: Tạo Calendar riêng (Khuyên dùng)
1. Mở **Google Calendar** → Tạo lịch mới tên **`Lịch Chạy Xe`** (để không lẫn với lịch cá nhân).
2. Vào *Cài đặt và chia sẻ* của lịch đó → Sao chép **ID lịch** (nếu không muốn dùng `primary`).

#### Bước 2: Dùng AI sinh code từ Prompt
1. Mở file `prompt_phat_trien_he_thong_dat_xe_google.md`, copy toàn bộ nội dung prompt.
2. Dán vào AI để nhận file `Code.gs` và `Index.html`.

#### Bước 3: Cài đặt Google Apps Script
1. Mở file Google Sheets `Quan_Ly_Dat_Xe`.
2. Chọn menu **Tiện ích mở rộng (Extensions) → Apps Script**.
3. Dán code `Code.gs` vào file mặc định. Nếu dùng Web App, bấm dấu `+` tạo file HTML tên `Index` và dán code `Index.html`.
4. Chạy thử hàm `setupHeThong()` (nếu AI tạo sẵn) và cấp quyền truy cập Google Sheets, Calendar, Gmail khi Google hỏi.

#### Bước 4: Triển khai (Deploy) & Kích hoạt tự động
- **Nếu dùng Apps Script Web App:**
  1. Bấm **Triển khai (Deploy) → Tùy chọn triển khai mới (New deployment)**.
  2. Chọn loại **Ứng dụng web (Web app)**.
  3. Mục *Thực thi với tư cách (Execute as)*: **Tôi (Me)**.
  4. Mục *Ai có quyền truy cập (Who has access)*: **Bất kỳ ai (Anyone)**.
  5. Sao chép **URL ứng dụng web** nhận được.
- **Nếu dùng Google Forms:**
  1. Trong Apps Script, vào mục **Kích hoạt (Triggers)** (biểu tượng đồng hồ bên trái).
  2. Thêm trình kích hoạt mới: chọn hàm xử lý → Sự kiện từ bảng tính → **Khi gửi biểu mẫu (On form submit)**.

#### Bước 5: Dựng website bằng Google Sites
1. Truy cập `sites.google.com` → Tạo trang mới.
2. Thiết kế đơn giản gồm: Banner dịch vụ, Loại xe & Bảng giá tham khảo, Chính sách đón trả, Thông tin liên hệ (SĐT/Zalo) & QR chuyển khoản.
3. Chèn **URL ứng dụng web** (hoặc **Google Form**) bằng công cụ **Nhúng (Embed)** ngay giữa trang.
4. Bấm **Xuất bản (Publish)**.

#### Bước 6: Tạo Dashboard trên Looker Studio (Tùy chọn)
1. Truy cập `lookerstudio.google.com` → Tạo báo cáo mới.
2. Chọn nguồn dữ liệu **Google Sheets** → Chọn file `Quan_Ly_Dat_Xe`, sheet `Don_Dat_Xe`.
3. Kéo thả biểu đồ cột (Doanh thu theo ngày/tháng), biểu đồ tròn (Tỷ lệ trạng thái đơn), thẻ điểm (Tổng lợi nhuận).

---

### PHẦN 4: CHECKLIST KIỂM THỬ (TESTING) TRƯỚC KHI VẬN HÀNH

- [ ] **Test 1 (Đặt xe hợp lệ):** Điền form đặt xe bình thường → Kiểm tra dòng mới xuất hiện trên `Don_Dat_Xe`, có `Ma_Don` và `Calendar_Event_ID`.
- [ ] **Test 2 (Đồng bộ Lịch):** Mở Google Calendar xem sự kiện đã hiện đúng ngày, giờ, tiêu đề và thông tin khách chưa.
- [ ] **Test 3 (Email):** Kiểm tra Gmail quản trị đã nhận được email đơn mới chưa; khách (nếu nhập email) có nhận được xác nhận chưa.
- [ ] **Test 4 (Giới hạn số khách):** Thử nhập số khách vượt quá `SO_KHACH_TOI_DA` (ví dụ nhập 5 hoặc 6 với xe 5 chỗ) xem hệ thống có chặn/cảnh báo không.
- [ ] **Test 5 (Doanh thu):** Chuyển trạng thái đơn sang `Hoàn thành`, nhập `Gia_Cuoc` và `Chi_Phi` → Kiểm tra `Loi_Nhuan` và sheet `Bao_Cao_Doanh_Thu` có tự động cập nhật đúng số không.