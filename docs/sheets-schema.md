# Thiết kế Cơ sở dữ liệu Google Sheets (`Quan_Ly_Dat_Xe`)

Tài liệu này mô tả chi tiết cấu trúc 3 sheet (tab), kiểu dữ liệu, quy tắc xác thực (Data Validation), cơ chế xác minh đơn hàng bằng Số điện thoại (SĐT), và toàn bộ công thức tính Doanh thu – Chi phí – Lợi nhuận.

> **Lưu ý:** Khi dán mã nguồn `apps-script/Code.gs` vào Google Sheets và chạy hàm `setupHeThong()`, toàn bộ 3 tab, dòng tiêu đề, định dạng cột, dropdown và công thức dưới đây sẽ được khởi tạo tự động. `Code.gs` tự nhận diện ngôn ngữ/vùng (`Locale`) của Google Sheets để dùng dấu `;` cho vùng **Việt Nam (`vi_VN`)** hoặc dấu `,` cho vùng **Mỹ (`en_US`)**, tránh lỗi `#ERROR!`.

---

## 1. Danh sách các Tab (Sheets)

| STT | Tên Tab (chính xác) | Mục đích |
| :---: | :--- | :--- |
| 1 | `Don_Dat_Xe` | Lưu toàn bộ đơn đặt xe, trạng thái xác minh SĐT, tài xế, doanh thu, chi phí, lợi nhuận và ID sự kiện Google Calendar. |
| 2 | `Bao_Cao_Doanh_Thu` | Tự động tổng hợp KPI tổng quan và bảng doanh thu/chi phí/lợi nhuận theo từng tháng (sẵn sàng kết nối Looker Studio). |
| 3 | `Cau_Hinh` | Chứa các tham số vận hành (tên dịch vụ, email quản trị, Calendar ID, số khách tối đa, thời lượng chuyến, chế độ chống trùng lịch) để không hardcode trong mã nguồn. |

---

## 2. Chi tiết Tab 1: `Don_Dat_Xe`

Hàng **1** là dòng tiêu đề (được cố định `Freeze row 1`). Dữ liệu đơn hàng bắt đầu từ hàng **2**.

| Cột | Tên tiêu đề (Hàng 1) | Kiểu dữ liệu / Định dạng | Bắt buộc | Quy tắc / Công thức / Ghi chú |
| :---: | :--- | :--- | :---: | :--- |
| **A** | `Ma_Don` | Text (`@`) | Có | Tự sinh theo định dạng `DX-YYYYMMDD-XXX` (VD: `DX-20261231-001`). |
| **B** | `Thoi_Gian_Dat` | Text / Datetime (`yyyy-MM-dd HH:mm:ss`) | Có | Thời điểm khách gửi yêu cầu theo múi giờ `Asia/Ho_Chi_Minh`. |
| **C** | `Ho_Ten` | Text | Có | Họ và tên khách hàng (dùng cho điều phối & lập hợp đồng điện tử). |
| **D** | `SDT` | Text (`@`) | Có | **Khóa xác minh đơn hàng.** Chuẩn hóa về 10 số Việt Nam (`0xxxxxxxxx`), định dạng Text để không mất số `0` ở đầu. |
| **E** | `Email` | Text | Không | Nếu khách nhập, hệ thống tự động gửi email tiếp nhận và email khi xác nhận/hủy đơn. |
| **F** | `Ngay_Don` | Text (`@`, `YYYY-MM-DD`) | Có | Lưu dạng chuỗi `YYYY-MM-DD` (VD: `2026-12-31`) để tránh sai lệch định dạng ngày giữa các locale và hỗ trợ `SUMIFS`/`COUNTIFS` theo tháng. |
| **G** | `Gio_Don` | Text (`@`, `HH:mm`) | Có | Giờ đón định dạng 24 giờ (VD: `08:30`, `14:15`). |
| **H** | `Diem_Don` | Text | Có | Địa chỉ đón khách chi tiết. |
| **I** | `Diem_Tra` | Text | Có | Địa chỉ trả khách chi tiết. |
| **J** | `Loai_Dich_Vu` | Dropdown | Có | Giá trị hợp lệ: `Nội đô`, `Sân bay`, `Liên tỉnh`. |
| **K** | `So_Khach` | Số nguyên (`0`) | Có | Mặc định `1` đến `4` (đối với xe 5 chỗ như VinFast VF 5: tối đa 4 khách + 1 tài xế = 5 người, tính cả trẻ em). |
| **L** | `Ghi_Chu` | Text | Không | Hành lý, yêu cầu đặc biệt, log xác minh/hủy đơn. |
| **M** | `Trang_Thai` | Dropdown | Có | `Chờ xác nhận`, `Đã xác nhận`, `Đang chạy`, `Hoàn thành`, `Hủy`. Mặc định khi tạo mới: `Chờ xác nhận`. |
| **N** | `Tai_Xe` | Text | Không | Tên tài xế phụ trách cuốc xe. |
| **O** | `Gia_Cuoc` | Số tiền (`#,##0`) | Không | Tổng tiền thu khách (VNĐ). Nhập khi chốt giá hoặc hoàn thành chuyến. |
| **P** | `Chi_Phi` | Số tiền (`#,##0`) | Không | Chi phí chuyến đi: sạc điện/xăng, cầu đường, bến bãi (VNĐ). |
| **Q** | `Loi_Nhuan` | Công thức (`#,##0`) | Tự động | `=IF(M2="Hoàn thành", O2-P2, 0)` (Apps Script tự chèn công thức cho từng dòng mới). |
| **R** | `Calendar_Event_ID` | Text (`@`) | Tự động | ID sự kiện trên Google Calendar để tự động cập nhật khi xác nhận hoặc xóa khi hủy chuyến. |
| **S** | `Xac_Minh_SDT` | Dropdown | Tự động | `Chờ xác minh SĐT`, `Khách tự xác nhận SĐT`, `Đã gọi/Zalo xác minh`, `Sai/Không liên lạc được`. |
| **T** | `Ghe_Tre_Em` | Dropdown | Tự động | `Có` / `Không` — Ghi nhận nhanh có trẻ em dưới 10 tuổi & cao dưới 1,35m cần ghế an toàn hay không. |
| **U** | `Canh_Bao_Trung_Lich` | Text | Tự động | `Không` hoặc `Cảnh báo: trùng X cuốc` nếu khung giờ đón đã có sự kiện trùng lịch. |

### Công thức cột `Loi_Nhuan` (Cột Q)
- **Theo từng dòng (mặc định được `Code.gs` ghi vào mỗi đơn mới):**
  ```excel
  =IF(M2="Hoàn thành", O2-P2, 0)
  ```
- **Tùy chọn nâng cao (ArrayFormula — chỉ dùng nếu bạn muốn 1 công thức duy nhất tại `Q2` cho toàn bộ cột và bỏ ghi công thức từng dòng):**
  ```excel
  =ARRAYFORMULA(IF(A2:A="", "", IF(M2:M="Hoàn thành", N(O2:O)-N(P2:P), 0)))
  ```

---

## 3. Chi tiết Tab 2: `Bao_Cao_Doanh_Thu`

### Phần A: Bảng KPI Tổng quan (Ô `A1:C11`)

| Ô | Chỉ số (Cột A) | Công thức (Cột B) | Định dạng |
| :---: | :--- | :--- | :--- |
| **2** | Tổng số cuốc đã nhận | `=COUNTA(Don_Dat_Xe!A2:A)` | `#,##0` |
| **3** | Cuốc chờ xác nhận | `=COUNTIF(Don_Dat_Xe!M2:M, "Chờ xác nhận")` | `#,##0` |
| **4** | Cuốc đã xác nhận / đang chạy | `=COUNTIF(Don_Dat_Xe!M2:M, "Đã xác nhận")+COUNTIF(Don_Dat_Xe!M2:M, "Đang chạy")` | `#,##0` |
| **5** | Cuốc hoàn thành | `=COUNTIF(Don_Dat_Xe!M2:M, "Hoàn thành")` | `#,##0` |
| **6** | Cuốc hủy | `=COUNTIF(Don_Dat_Xe!M2:M, "Hủy")` | `#,##0` |
| **7** | Tỷ lệ hoàn thành | `=IFERROR(B5/B2, 0)` | `0.0%` |
| **8** | Tổng doanh thu (Hoàn thành) | `=SUMIF(Don_Dat_Xe!M2:M, "Hoàn thành", Don_Dat_Xe!O2:O)` | `#,##0 "₫"` |
| **9** | Tổng chi phí (Hoàn thành) | `=SUMIF(Don_Dat_Xe!M2:M, "Hoàn thành", Don_Dat_Xe!P2:P)` | `#,##0 "₫"` |
| **10** | Tổng lợi nhuận ròng | `=SUM(Don_Dat_Xe!Q2:Q)` | `#,##0 "₫"` |
| **11** | Lợi nhuận TB / cuốc hoàn thành | `=IFERROR(B10/B5, 0)` | `#,##0 "₫"` |

### Phần B: Bảng Tổng hợp Doanh thu theo Tháng (Hàng `14` là tiêu đề, dữ liệu từ `15` đến `26`)

| Cột | Tiêu đề (Hàng 14) | Công thức mẫu tại Hàng 15 (VD: `A15` = `2026-01`) |
| :---: | :--- | :--- |
| **A** | `Thang` (`YYYY-MM`) | `2026-01` ... `2026-12` (định dạng Text `@`) |
| **B** | `Tong_Cuoc` | `=COUNTIFS(Don_Dat_Xe!$F$2:$F, A15&"*")` |
| **C** | `Hoan_Thanh` | `=COUNTIFS(Don_Dat_Xe!$F$2:$F, A15&"*", Don_Dat_Xe!$M$2:$M, "Hoàn thành")` |
| **D** | `Huy` | `=COUNTIFS(Don_Dat_Xe!$F$2:$F, A15&"*", Don_Dat_Xe!$M$2:$M, "Hủy")` |
| **E** | `Doanh_Thu` | `=SUMIFS(Don_Dat_Xe!$O$2:$O, Don_Dat_Xe!$F$2:$F, A15&"*", Don_Dat_Xe!$M$2:$M, "Hoàn thành")` |
| **F** | `Chi_Phi` | `=SUMIFS(Don_Dat_Xe!$P$2:$P, Don_Dat_Xe!$F$2:$F, A15&"*", Don_Dat_Xe!$M$2:$M, "Hoàn thành")` |
| **G** | `Loi_Nhuan_Rong` | `=SUMIFS(Don_Dat_Xe!$Q$2:$Q, Don_Dat_Xe!$F$2:$F, A15&"*", Don_Dat_Xe!$M$2:$M, "Hoàn thành")` |

> **Dòng Tổng cộng (Hàng 27):** Dùng `=SUM(B15:B26)` tương ứng cho các cột `B` đến `G`.

### Phần C: Công thức `QUERY` thống kê theo Ngày (tùy chọn đặt tại `A30`)

Nếu muốn xem doanh thu tự động gom theo từng ngày đón (`Ngay_Don`):

```excel
=IFERROR(QUERY(Don_Dat_Xe!A1:Q, "SELECT F, COUNT(A), SUM(O), SUM(P), SUM(Q) WHERE M = 'Hoàn thành' GROUP BY F ORDER BY F DESC LABEL F 'Ngày đón', COUNT(A) 'Số cuốc HT', SUM(O) 'Doanh thu', SUM(P) 'Chi phí', SUM(Q) 'Lợi nhuận'", 1), "Chưa có dữ liệu hoàn thành")
```

### Phần D: Công thức `QUERY` thống kê theo Loại dịch vụ (tùy chọn đặt tại `G30` hoặc tab riêng)

```excel
=IFERROR(QUERY(Don_Dat_Xe!A1:Q, "SELECT J, COUNT(A), SUM(O), SUM(Q) WHERE M = 'Hoàn thành' GROUP BY J ORDER BY SUM(O) DESC LABEL J 'Loại dịch vụ', COUNT(A) 'Số cuốc HT', SUM(O) 'Doanh thu', SUM(Q) 'Lợi nhuận'", 1), "Chưa có dữ liệu hoàn thành")
```

---

## 4. Chi tiết Tab 3: `Cau_Hinh`

Hàng **1** gồm 3 cột: `Tham_So` (Cột A), `Gia_Tri` (Cột B), `Mo_Ta` (Cột C).

| Tham số (Cột A) | Giá trị mặc định (Cột B) | Mô tả (Cột C) |
| :--- | :--- | :--- |
| `TEN_DICH_VU` | `Xe Dịch Vụ 5 Chỗ (VF 5)` | Tên thương hiệu hiển thị trên form đặt xe và tiêu đề email. |
| `EMAIL_ADMIN` | `youremail@gmail.com` | Email nhận thông báo đơn mới, xác minh SĐT và yêu cầu hủy đơn. **Cần sửa thành email thật của bạn.** |
| `SDT_HOTLINE` | `0901234567` | Số điện thoại/Zalo điều phối hiển thị cho khách hàng. **Cần sửa thành SĐT thật.** |
| `CALENDAR_ID` | `primary` | Nhập `primary` (lịch mặc định) hoặc dán **ID lịch** của lịch riêng `Lịch Chạy Xe`. |
| `SO_CHO_NGOI_XE` | `5` | Tổng số chỗ ngồi thiết kế của xe (bao gồm 1 tài xế). Dùng để hiển thị cảnh báo pháp lý. |
| `SO_KHACH_TOI_DA` | `4` | Số hành khách tối đa được phép đặt (xe 5 chỗ = `4` khách + 1 tài xế = 5 người). |
| `SO_XE_DANG_HOAT_DONG` | `1` | Số lượng xe sẵn sàng chạy song song. Trùng lịch chỉ bật khi số cuốc cùng khung giờ >= giá trị này. |
| `CHAN_KHI_TRUNG_LICH` | `FALSE` | `TRUE`: Chặn khách đặt nếu khung giờ đã kín xe. `FALSE`: Vẫn nhận đơn nhưng gắn cờ cảnh báo trùng lịch để điều phối xử lý. |
| `THOI_LUONG_MAC_DINH_PHUT` | `120` | Thời lượng sự kiện mặc định trên Calendar (phút) nếu loại dịch vụ không có cấu hình riêng. |
| `THOI_LUONG_NOI_DO_PHUT` | `90` | Thời lượng dự kiến chuyến `Nội đô` (phút). |
| `THOI_LUONG_SAN_BAY_PHUT` | `120` | Thời lượng dự kiến chuyến `Sân bay` (phút). |
| `THOI_LUONG_LIEN_TINH_PHUT` | `240` | Thời lượng dự kiến chuyến `Liên tỉnh` (phút). |
| `MUI_GIO` | `Asia/Ho_Chi_Minh` | Múi giờ chuẩn của hệ thống. |
| `SDT_ADMIN` | `0901234567` | SĐT Admin để mở lịch quản lý khi nhập vào ô Tra cứu (hỗ trợ nhiều số cách nhau bằng dấu phẩy; để trống sẽ tự dùng `SDT_HOTLINE`). |
| `MAT_KHAU_ADMIN` | `123456` | Mật khẩu mở lịch quản lý sau khi nhập `SDT_ADMIN` (hỗ trợ tương thích ngược với `MA_PIN_ADMIN`). **Nên đổi ngay.** |

> **Khả năng tương thích tham số:** `Code.gs` tự động hỗ trợ cả tên tham số cũ `SO_GHE_TOI_DA` (fallback cho `SO_KHACH_TOI_DA`) và `THOI_LUONG_CHUYEN_MAC_DINH` (fallback cho `THOI_LUONG_MAC_DINH_PHUT`) nếu bạn đã tạo sheet thủ công trước đó.
