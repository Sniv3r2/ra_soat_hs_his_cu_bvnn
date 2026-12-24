# Rà soát hồ sơ EMR — HIS cũ (BVNN)

App Windows (PowerShell 5.1, không cần cài Python/Node) rà soát chữ ký số EMR, đối chiếu chứng từ theo ngày và ký HSM khi đến lượt tài khoản đăng nhập.

## Tính năng
- Đăng nhập HIS qua popup khi mở app (không lưu mật khẩu).
- Nhập hàng loạt mã hồ sơ (12 số) hoặc mã bệnh nhân (10 số — lấy tất cả các đợt), hỗ trợ dán từ Excel hoặc nạp `.xlsx`, `.csv`, `.txt`.
- Rà chữ ký theo 24 mục trong `HIS_Tool/audit_rules.json` hoặc toàn bộ văn bản EMR; tự phân trang hồ sơ dài ngày.
- Đối chiếu chứng từ tại menu **Đối chiếu theo ngày**: CLVT/MRI, phiếu chăm sóc, phiếu chức năng sống (cùng ngày); truyền máu, phẫu thuật (±1 ngày); phiếu công khai thuốc (theo đợt).
- Xem PDF, ký HSM, mở nhanh **HIS Desktop**, xuất Excel `.xlsx` 3 sheet và cập nhật tại **Trợ giúp → Cập nhật ứng dụng...**.

## Cài đặt
- **Dùng bộ cài (khuyên dùng):** Tải `Setup_RaSoatHoSoEMR.exe` tại [Releases](https://github.com/Sniv3r2/ra_soat_hs_his_cu_bvnn/releases), nhấp đúp để cài vào `%LOCALAPPDATA%\RaSoatHoSoEMR` (không cần quyền Admin).
- **Chạy từ mã nguồn:** Mở `Chay_Ra_Soat_Ky_So.bat`. Nếu đường dẫn `HIS.exe` hoặc máy chủ khác mặc định, chỉnh tại **Công cụ → Cấu hình...**.

> Không commit `HIS_Tool/config.json`, file Excel/PDF hoặc dữ liệu bệnh nhân lên GitHub.
