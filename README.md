# Rà soát hồ sơ EMR — HIS cũ (BVNN)

Ứng dụng Windows chạy trên PowerShell 5.1 (không cần cài Python hay Node.js) để rà soát chữ ký số trên EMR, đối chiếu chứng từ theo ngày và ký số HSM trực tiếp cho các văn bản đang ở lượt của tài khoản đăng nhập.

## Tính năng chính
- Đăng nhập bằng tài khoản HIS qua popup ngay khi mở ứng dụng (không lưu mật khẩu).
- Nhập hàng loạt **mã hồ sơ** (12 số) hoặc **mã bệnh nhân** (10 số — tự lấy tất cả các đợt điều trị) bằng cách dán từ Excel, gõ trực tiếp hoặc nạp từ file `.xlsx`, `.csv`, `.txt`.
- Rà soát chữ ký theo 24 mục giấy tờ trong `HIS_Tool/audit_rules.json` (có thể bật **Rà toàn bộ văn bản EMR**). Tự động phân trang cho hồ sơ dài ngày có trên 200 văn bản.
- Đối chiếu chứng từ theo ngày (bật/tắt tại menu **Đối chiếu theo ngày**):
  - CLVT / MRI — biên bản hội chẩn (cùng ngày)
  - Y lệnh thuốc — phiếu công khai thuốc (theo đợt điều trị — ký 1 lần lúc ra viện)
  - Tờ điều trị — phiếu chăm sóc (cùng ngày)
  - Truyền máu — biên bản hội chẩn (±1 ngày)
  - Phẫu thuật — biên bản hội chẩn (±1 ngày)
- Mở nhanh PDF, ký số HSM (khi đến lượt tài khoản đang đăng nhập), copy mã và mở thẳng **HIS Desktop**, xuất báo cáo Excel `.xlsx` 3 sheet (giữ nguyên số `0` đầu).
- Tự kiểm tra và cập nhật phiên bản mới tại menu **Trợ giúp → Cập nhật ứng dụng...** (không ghi đè `config.json` cá nhân).

## Cài đặt trên máy Windows khác

### Cách 1: Bộ cài đặt 1-click (khuyên dùng)
1. Tải `Setup_RaSoatHoSoEMR.exe` tại trang [Releases](https://github.com/Sniv3r2/ra_soat_hs_his_cu_bvnn/releases).
2. Nhấp đúp để cài vào `%LOCALAPPDATA%\RaSoatHoSoEMR` (không cần quyền Administrator).
3. Mở ứng dụng từ biểu tượng **Rà soát hồ sơ EMR** trên Desktop hoặc Start Menu.

### Cách 2: Chạy trực tiếp từ mã nguồn
1. Clone hoặc tải ZIP repo này.
2. Nhấp đúp `Chay_Ra_Soat_Ky_So.bat`.
3. Lần chạy đầu, ứng dụng tự tạo `HIS_Tool/config.json` từ `HIS_Tool/config.default.json`. Nếu đường dẫn `HIS.exe` hoặc địa chỉ máy chủ khác, vào menu **Công cụ → Cấu hình...** để chỉnh.

## Lưu ý bảo mật
- File `HIS_Tool/config.json` cá nhân, file Excel, PDF và dữ liệu bệnh nhân đã được chặn trong `.gitignore`. Không commit thông tin đăng nhập hay dữ liệu bệnh nhân lên kho mã nguồn công khai.
