# AI AGI_2 — Dashboard Phân Tích Chi Phí Hợp Đồng

**Theo dõi chi phí vận hành kho NTB** — Dashboard web hiện đại, live data, chạy ngầm.

---

## 📋 Mục lục

- [Giới thiệu](#giới-thiệu)
- [Tính năng chính](#tính-năng-chính)
- [Yêu cầu hệ thống](#yêu-cầu-hệ-thống)
- [Cài đặt nhanh](#cài-đặt-nhanh)
- [Chạy dashboard](#chạy-dashboard)
- [Tự động chạy ngầm](#tự-động-chạy-ngầm)
- [Cách sử dụng](#cách-sử-dụng)
- [Cấu trúc dự án](#cấu-trúc-dự-án)
- [Đóng góp](#đóng-góp)

---

## Giới thiệu

Dự án **AI AGI_2** là dashboard web chuyên theo dõi chi phí hợp đồng, được xây dựng để phân tích dữ liệu từ file Excel (THEO DOI HOP DONG-2_Optimized.xlsx). 

Dashboard được thiết kế với:
- Đồng bộ dữ liệu **live** (tự động đọc file Excel mới nhất)
- Giao diện hiện đại, tối ưu cho theo dõi chi phí
- Chạy trên bất kỳ máy Windows nào (không hardcode ổ đĩa)
- Tự động chạy ngầm qua batch + VBS

---

## Tính năng chính

- **Dữ liệu live**: Tự động đồng bộ từ file Excel (hỗ trợ OneDrive)
- **Lọc thông minh**: Multi-select (Năm, Loại CP, Kho, Tháng, Tiểu mục)
- **Bảng phân tích**: Matrix table (Loại CP × Năm), Bar Chart so sánh kho
- **Danh sách chi tiết**: 9 cột, có tổng cộng, phân trang, xuất Excel
- **KPI cards**: Tổng tiền, số mục, trung bình, hạng mục cao nhất
- **Theme**: Sáng / Tối (đang ưu tiên sáng)
- **Bảo mật**: Auth đơn giản (admin/khontb), localStorage 8 giờ

---

## Yêu cầu hệ thống

- Windows 10/11
- Python 3.10+
- `pip install -r requirements.txt`
- Node.js (cho SheetJS)
- File Excel: `THEO DOI HOP DONG-2_Optimized.xlsx` (đặt trong OneDrive hoặc thư mục project)

---

## Cài đặt nhanh

1. Mở terminal trong thư mục dự án
2. Cài dependencies:
   ```bash
   pip install -r requirements.txt
   npm install xlsx.full.min.js   # hoặc copy file xlsx.full.min.js vào thư mục
   ```
3. Đảm bảo file Excel nằm ở vị trí hợp lệ (hoặc chỉnh server.py)

---

## Chạy dashboard

```bash
python server.py
```

Truy cập: `http://localhost:8080`

---

## Tự động chạy ngầm

1. Chạy file `CAI_DAT_TU_DONG.bat` (sau khi cài đặt)
2. Hoặc dùng `start_server_silent.vbs` (Windows Service)

---

## Cấu trúc dự án

```
D:\AI AGI_Theo dõi chi phí (R)\
├── README.md              ← file này
├── CLAUDE.md
├── index.html             ← Giao diện chính
├── index.css              ← Theme sáng/tối
├── app.js                 ← Logic filter, chart, table
├── dashboard_data.js      ← Cache dữ liệu
├── server.py              ← Backend Python + PowerShell
├── THEO DOI HOP DONG-2_Optimized.xlsx
└── requirements.txt
```

---

## Đóng góp

Mọi ý tưởng cải tiến, bug report, hoặc feature request đều chào đón! 

Tôi có thể chỉnh sửa giao diện hiện đại hơn, thêm tính năng export PDF, dark/light mode nâng cao, v.v.

Cảm ơn bạn đã sử dụng AI AGI_2! 🚀
