# HANDOFF: Tài liệu API & Kiến trúc Inventec HIS (`2.51.0`) — Xây dựng App Rà soát Hồ sơ Bệnh án

Tài liệu này tổng hợp toàn bộ kiến trúc dịch vụ, giao thức xác thực, danh mục API đã kiểm chứng thực tế, quy tắc lọc dữ liệu và các lưu ý kỹ thuật thu được trong quá trình tích hợp với hệ thống **Inventec HIS (bản Desktop `2.51.0`)** để dùng làm đầu vào trực tiếp khi xây dựng ứng dụng **Rà soát hồ sơ bệnh án**.

> [!IMPORTANT]
> Tài liệu không chứa mật khẩu, token, hay thông tin cá nhân bệnh nhân (PII). Khi triển khai app, luôn yêu cầu người dùng đăng nhập bằng tài khoản HIS được phân quyền, không hardcode mật khẩu trong mã nguồn và tuân thủ quy định bảo mật dữ liệu y tế.

---

## 1. Tổng quan kiến trúc Inventec HIS & Bản đồ máy chủ

Phần mềm Desktop `HIS.exe` (`c:\Users\backup\Downloads\2.51.0\2.51.0\HIS.exe`) là client .NET Framework 4.5 giao tiếp với nhiều backend microservice REST tách biệt. Địa chỉ máy chủ được đọc từ:
- `c:\Users\backup\Downloads\2.51.0\2.51.0\HIS.exe.config`
- `c:\Users\backup\Downloads\2.51.0\2.51.0\ConfigSystem.xml`
- Registry người dùng: `HKCU\Software\INVENTEC\EMR.INTERGRATE` (`ACS_BASE_URI`, `EMR_BASE_URI`, `FSS_BASE_URI`)

| Dịch vụ | Vai trò | Base URI (đã kiểm chứng) | Nguồn cấu hình |
| --- | --- | --- | --- |
| **ACS** | Xác thực, cấp/gia hạn/hủy token | `http://10.0.0.27:1401` | `HIS.exe.config` (`Inventec.Token.ClientSystem.Acs.Base.Uri`) |
| **MOS** | Nghiệp vụ KCB: bệnh nhân, điều trị, buồng bệnh, y lệnh, PTTT, danh mục | `http://10.0.0.27:1408` | `ConfigSystem.xml` (`KEY__MOS_BASE_URI`) |
| **SDA** | Quản trị cấu hình & log sự kiện | `http://10.0.0.27:1410` | `ConfigSystem.xml` (`KEY__SDA_BASE_URI`) |
| **SAR** | Báo cáo | `http://10.0.0.27:1409` | `ConfigSystem.xml` (`KEY__SAR_BASE_URI`) |
| **MRS** | Tổng hợp báo cáo | `http://10.0.0.12:1413` | `ConfigSystem.xml` (`KEY__MRS_BASE_URI`) |
| **LIS** | Xét nghiệm | `http://10.0.0.27:1414` | `ConfigSystem.xml` (`KEY__LIS_BASE_URI`) |
| **EMR** | Bệnh án điện tử, văn bản ký số, luồng ký, phiên bản | `http://10.0.0.12:1415` | `ConfigSystem.xml` (`KEY__EMR_BASE_URI`) |
| **FSS** | Lưu trữ file vật lý (PDF văn bản EMR, ảnh/tệp đính kèm) — IIS FSS v1.7x64 | `http://10.0.0.12:1435` | `ConfigSystem.xml` (`KEY__FSS_BASE_URI`) |

- **`ApplicationCode`:** `HIS` (`HIS.exe.config`: `Inventec.Desktop.ApplicationCode`).
- **Phạm vi dữ liệu thời gian trên server HIS cũ (`10.0.0.27`):**
  - Hồ sơ `Buồng điều trị nội trú - Ngoại CT` (`BED_ROOM_ID = 40`) có dữ liệu đầy đủ năm 2025 và đến khoảng **`18/08/2026`**; tháng `09/2026` và `10/2026` trả `0` bản ghi.
  - Các mã hồ sơ kiểu `NH2608...` không tồn tại trên MOS `10.0.0.27` (thuộc hệ thống/cơ sở mới).
  - Các hồ sơ năm `2024` (đến đầu `01/2025`) phần lớn có `EMR = 0` trên `10.0.0.12:1415` (chưa áp dụng ký số EMR).
  - Từ `02/2025` trở đi có dữ liệu EMR đầy đủ; tuy nhiên cá biệt một số file PDF giai đoạn `02–03/2025` trả `404` trên FSS `10.0.0.12:1435` dù vẫn có bản ghi metadata trên EMR (cần kiểm tra tình trạng tồn tại file khi rà soát).

---

## 2. Giao thức xác thực & gọi REST API

### 2.1. Luồng Token trên ACS (`http://10.0.0.27:1401`)

1. **Đăng nhập — `GET /api/Token/Login`**
   - Header: `Authorization: Basic <Base64(UTF8("HIS:<LOGIN_NAME>:<PASSWORD>"))>`
   - Response JSON chuẩn:
     ```json
     {
       "Success": true,
       "Data": {
         "TokenCode": "<TOKEN_CODE>",
         "RenewCode": "<RENEW_CODE>",
         "ExpireTime": "2026-12-16T00:00:00+07:00",
         "User": { "LoginName": "<LOGIN_NAME>", "UserName": "<DISPLAY_NAME>" }
       },
       "Param": { "Messages": [], "BugCodes": [], "HasException": false }
     }
     ```
2. **Gia hạn — `api/Token/Renew`** (dùng `RenewCode` khi gần hết hạn).
3. **Đăng xuất — `POST /api/Token/Logout`** (fallback `GET` nếu server yêu cầu)
   - Headers:
     - `TokenCode: <TOKEN_CODE>`
     - `ApplicationCode: HIS`
   - *Luôn gọi `Logout` trong `finally` / `FormClosing`.*

> Lưu ý: `HIS.exe` Desktop cũng cache token hiện tại ở `HKCU\Software\INVENTEC\Token` (`TKC`, `RNC`, `EXP`), nhưng app rà soát nên tự gọi `api/Token/Login` bằng tài khoản người dùng nhập vào thay vì đọc trực tiếp registry.

### 2.2. Quy ước truyền tham số tới MOS / EMR / SDA

Mọi API nghiệp vụ đều yêu cầu 2 HTTP Headers:
```http
TokenCode: <TOKEN_CODE>
ApplicationCode: HIS
```

- **Với request `GET`:**
  1. Tạo JSON wrapper:
     ```json
     {
       "CommonParam": { "Start": 0, "Limit": 200 },
       "ApiData": { /* filter object */ }
     }
     ```
  2. Encode UTF-8 → Base64 → URL-encode (`Uri.EscapeDataString` / `urllib.parse.quote(..., safe="")`).
  3. Gọi: `GET <BASE_URI>/<uri>?param=<ENCODED_BASE64_JSON>`
- **Với request `POST`:**
  - Header `Content-Type: application/json; charset=utf-8`
  - Body JSON: `{ "CommonParam": {}, "ApiData": { /* SDO object */ } }`
- **Response chuẩn (`ApiResultObject<T>`):**
  - `Success` (`bool`), `Data` (`T`), `Param` (`Start`, `Limit`, `Count`, `Messages`, `BugCodes`, `MessageCodes`, `HasException`).

### 2.3. Quy ước định dạng dữ liệu HIS

| Quy ước | Chi tiết |
| --- | --- |
| Thời gian | Số nguyên `Int64` dạng `yyyyMMddHHmmss` (VD: `20260120161600` = `20/01/2026 16:16:00`). Ngày không giờ thường là `yyyyMMdd000000`. |
| Ngày sinh thiếu ngày/tháng | Nếu `IS_HAS_NOT_DAY_DOB == 1` thì chỉ lấy 4 chữ số đầu (`yyyy`) của `DOB` / `TDL_PATIENT_DOB`. |
| Mã điều trị (`TREATMENT_CODE`) | Chuỗi 12 chữ số đệm `0` đầu (VD: `"1234567"` → `"000001234567"`). |
| Mã bệnh nhân (`PATIENT_CODE`) | Chuỗi 10 chữ số đệm `0` đầu (VD: `"0000123456"`). |
| Bệnh kèm theo (`ICD_SUB_CODE`, `ICD_TEXT`) | Chuỗi các mã/tên phân tách bằng `;`, **thường có dấu `;` dư ở đầu** (cần strip `^;+`). |
| Ký hiệu BN ký trong `EMR.SIGNERS` | Người bệnh ký điện tử được biểu diễn dưới dạng `#@!@#<PATIENT_CODE>` (VD: `#@!@#0000123456`). |
| Kiểu xóa mềm | Trên MOS/EMR nhiều bảng dùng `IS_DELETE = 0/1` (nhưng filter `EmrDocumentViewFilter.IS_DELETE` nhận `false`/`true`). |

---

## 3. Danh mục API đã kiểm chứng thực tế

### 3.1. MOS (`http://10.0.0.27:1408`) — Bệnh nhân & Đợt điều trị

| Endpoint | Method | Filter (`ApiData`) chính | Trường dữ liệu quan trọng |
| --- | --- | --- | --- |
| `api/HisTreatment/GetView` | GET | `TREATMENT_CODE__EXACT`, `PATIENT_CODE__EXACT`, `PATIENT_ID`, `TDL_HEIN_CARD_NUMBER__EXACT`, `IN_TIME_FROM`, `IN_TIME_TO`, `OUT_TIME_FROM`, `OUT_TIME_TO`, `DOB_FROM`, `DOB_TO`, `ID`, `KEY_WORD__VIR_PATIENT_NAME__PATIENT_CODE__TREATMENT_CODE__GENDER_NAME` | `ID`, `TREATMENT_CODE`, `PATIENT_ID`, `TDL_PATIENT_CODE`, `IN_CODE`, `STORE_CODE`, `TDL_PATIENT_NAME`, `TDL_PATIENT_DOB`, `TDL_PATIENT_GENDER_NAME`, `TDL_PATIENT_ADDRESS`, `TDL_PATIENT_MOBILE`, `TDL_PATIENT_PHONE`, `TDL_PATIENT_CCCD_NUMBER`, `TDL_HEIN_CARD_NUMBER`, `TDL_HEIN_MEDI_ORG_CODE/NAME`, `IN_TIME`, `CLINICAL_IN_TIME`, `OUT_TIME`, `LAST_DEPARTMENT_NAME`, `END_DEPARTMENT_NAME`, `END_ROOM_NAME`, `ICD_CODE`, `ICD_NAME`, `ICD_SUB_CODE`, `ICD_TEXT`, `TREATMENT_RESULT_NAME`, `TREATMENT_END_TYPE_NAME` |
| `api/HisPatient/GetView` | GET | `ID`, `PATIENT_CODE__EXACT`, `CCCD_CMND_PASSPORT`, `PATIENT_NAME`, `DOB_FROM`, `DOB_TO`, `KEY_WORD` | `ID`, `PATIENT_CODE`, `VIR_PATIENT_NAME`, `DOB`, `IS_HAS_NOT_DAY_DOB`, `GENDER_NAME`, `VIR_ADDRESS`, `MOBILE`, `PHONE`, `CCCD_NUMBER`, `CMND_NUMBER`, `TDL_HEIN_CARD_NUMBER`, `ETHNIC_NAME`, `CAREER_NAME`, `RELATIVE_NAME`, `RELATIVE_TYPE`, `RELATIVE_MOBILE`, `RELATIVE_PHONE` |
| `api/HisTreatmentFile/Get` | GET | `TREATMENT_ID` | Tệp đính kèm trực tiếp ở cấp điều trị (ít dùng hơn EMR; thường trả `0` ở nhiều hồ sơ). |

*(Lưu ý: `V_HIS_PATIENT.VIR_ADDRESS` thường sạch/mới hơn `V_HIS_TREATMENT.TDL_PATIENT_ADDRESS`. Nên gộp không trùng `MOBILE`, `PHONE`, `TDL_PATIENT_MOBILE`, `TDL_PATIENT_PHONE`.)*

### 3.2. MOS — Khoa, Phòng, Buồng bệnh & Lượt vào buồng

| Endpoint | Method | Filter (`ApiData`) chính | Ghi chú |
| --- | --- | --- | --- |
| `api/HisRoom/GetView` | GET | `IS_ACTIVE = 1` | Danh mục toàn bộ phòng/buồng (`ID`, `ROOM_CODE`, `ROOM_NAME`, `DEPARTMENT_CODE`, `ROOM_TYPE_ID`, `ROOM_TYPE_CODE` như `XL`, `KH`, `TD`, `GI`, `LT`, `BP`). |
| `api/HisBedRoom/GetView` | GET | `DEPARTMENT_ID`, `DEPARTMENT_IDs` | Danh mục buồng điều trị (`ID`, `ROOM_ID`, `BED_ROOM_CODE`, `BED_ROOM_NAME`). |
| `api/HisTreatmentBedRoom/GetLView` | GET | `BED_ROOM_ID`, `BED_ROOM_IDs`, `ADD_TIME_FROM`, `ADD_TIME_TO`, `REMOVE_TIME_FROM`, `IS_IN_ROOM`, `TREATMENT_ID`, `TREATMENT_IDs`, `TREATMENT_CODE`, `PATIENT_CODE`, `DEPARTMENT_IDs` | **Khuyên dùng** thay cho `GetView` vì có đủ `ADD_TIME_FROM` và trả kèm `TDL_PATIENT_*`, `IN_TIME`, `OUT_TIME`, `ICD_*`, `TDL_HEIN_CARD_NUMBER`, `PATIENT_TYPE_NAME`. |
| `api/HisTreatmentBedRoom/GetView` | GET | `TREATMENT_ID`, `BED_ROOM_ID`, `ADD_TIME_TO`, `REMOVE_TIME_FROM` | *Không có `ADD_TIME_FROM` trong `HisTreatmentBedRoomViewFilter` — tránh dùng khi lọc khoảng ngày vào buồng.* |

**Mã khoa & buồng đã xác minh (Khoa Ngoại CT):**
- `DEPARTMENT_ID = 51`, `DEPARTMENT_CODE = "KNGOAI"`
- **`BED_ROOM_ID = 40`**, `ROOM_ID = 103`, `BED_ROOM_CODE = "BNGOAI1"`, `BED_ROOM_NAME = "Buồng điều trị nội trú - Ngoại CT"`
- Các buồng khác cùng khoa `KNGOAI`: `182` (`BNGOAI2`), `183` (`BNGOAI3`), `184` (`BNGOAI4`), `185` (`BNGOAI5`), `522` (`BNNGOAI6`), `843` (`BNNGOAI7`), `742` (`BNGOAI7`), `743` (`BNGOAI8`), `744` (`BNGOAI9`), `844` (`BNGOAI4_1`), `845` (`BNGOAI2_1`).

> [!WARNING]
> **`HisTreatmentBedRoom/GetLView` bỏ qua `Start` và `Limit` trong `CommonParam`:** kể cả truyền `Limit = 5` hoặc `Start = 5`, server vẫn trả toàn bộ bản ghi khớp `ADD_TIME_FROM`/`ADD_TIME_TO` trong 1 response. Nếu viết vòng lặp phân trang chỉ kiểm tra `batch.Count < limit` sẽ bị **vòng lặp vô hạn**. Luôn kiểm tra `$addedNewCount -eq 0` (khử trùng theo `ID`) để thoát vòng lặp.

### 3.3. MOS — Dịch vụ kỹ thuật, Y lệnh & Phẫu thuật (PTTT)

**Bảng `HIS_SERVICE_TYPE` (`GET api/HisServiceType/Get`):**

| ID | Mã | Tên | ID | Mã | Tên |
| ---: | --- | --- | ---: | --- | --- |
| `1` | `KH` | Khám | `9` | `NS` | Nội soi *(chẩn đoán)* |
| `2` | `XN` | Xét nghiệm | `10` | `SA` | Siêu âm |
| `3` | `HA` | Chẩn đoán hình ảnh | **`11`** | **`PT`** | **Phẫu thuật** |
| `4` | `TT` | Thủ thuật | `12` | `CL` | Khác |
| `5` | `CN` | Thăm dò chức năng | `13` | `PH` | Phục hồi chức năng |
| `6` | `TH` | Thuốc | `14` | `MA` | Máu |
| `7` | `VT` | Vật tư | `15` | `GB` | Giải phẫu bệnh lý |
| `8` | `GI` | Giường | `16` | `AN` | Suất ăn |

| Endpoint | Method | Filter (`ApiData`) | Trường dữ liệu quan trọng |
| --- | --- | --- | --- |
| `api/HisSereServ/Get` | GET | `TREATMENT_IDs` *(lô 50)*, `TDL_SERVICE_TYPE_ID` (`11` = PT), `HAS_EXECUTE = true` | `ID`, `SERVICE_REQ_ID`, `TDL_TREATMENT_ID`, `TDL_TREATMENT_CODE`, `TDL_SERVICE_CODE`, `TDL_SERVICE_NAME`, `TDL_INTRUCTION_TIME`, `IS_NO_EXECUTE` (`null`/`0` = có thực hiện), `AMOUNT` |
| `api/HisSereServPttt/GetView` | GET | `SERE_SERV_IDs` *(lô 50)* | `SERE_SERV_ID`, `PTTT_METHOD_NAME`, `REAL_PTTT_METHOD_NAME`, `PTTT_GROUP_NAME` (`P1`, `P2`, `PDB`, ...), `MANNER` |
| `api/HisServiceReq/Get` | GET | `IDs` *(lô 50)* | `ID`, `SERVICE_REQ_CODE`, `SERVICE_REQ_STT_ID` (`2` = đang thực hiện, `3` = hoàn thành), `INTRUCTION_TIME`, `START_TIME`, `FINISH_TIME`, `EXECUTE_USERNAME` |

**Quy tắc phân loại 3 nhóm phẫu thuật đã kiểm chứng** (trên chuỗi chuẩn hóa bỏ dấu `TDL_SERVICE_NAME | REAL_PTTT_METHOD_NAME | PTTT_METHOD_NAME`, chỉ xét `TDL_SERVICE_TYPE_ID = 11`, `HAS_EXECUTE = true`, `IS_NO_EXECUTE != 1`, `SERVICE_REQ_STT_ID in [2, 3]`):
- **Kết hợp xương:** khớp regex `(\bkhx\b|ket hop xuong)` **VÀ KHÔNG khớp** `(rut dinh|thao phuong tien|thao nep|thao vit)` (để loại bỏ các ca rút đinh/tháo phương tiện KHX).
- **Nội soi:** khớp `noi soi` (chỉ trong `PT = 11`, không lẫn nội soi chẩn đoán `NS = 9`). *Lưu ý: các bệnh nhân đa chấn thương/đồng điều trị tại Ngoại CT có thể phát sinh hiếm gặp `PT nội soi cắt phần phụ`, `PT nội soi chỉnh hình vách ngăn mũi`, `PT nội soi viêm phúc mạc do viêm ruột thừa`.*
- **Thay khớp:** khớp `thay\s+(toan bo\s+|ban phan\s+)?khop`.

### 3.4. EMR (`http://10.0.0.12:1415`) & FSS (`http://10.0.0.12:1435`)

| Endpoint | Method | Filter / Body (`ApiData`) | Vai trò / Trường chính |
| --- | --- | --- | --- |
| `api/EmrTreatment/Get` | GET | `TREATMENT_CODE__EXACT`, `PATIENT_CODE__EXACT`, `TREATMENT_CODEs` | Ánh xạ `TREATMENT_CODE` sang `EMR_TREATMENT.ID`, kiểm tra `STORE_TIME`, `STORE_CODE`, `CURRENT_DEPARTMENT_CODE`. |
| `api/EmrDocument/GetView` | GET | `TREATMENT_CODE__EXACT`, `PATIENT_CODE__EXACT`, `IS_DELETE: false` *(Limit: 200)* | Danh sách văn bản EMR. Trường rà soát: `ID`, `DOCUMENT_CODE`, `DOCUMENT_NAME`, `DOCUMENT_TYPE_CODE`, `DOCUMENT_TYPE_NAME`, `DOCUMENT_GROUP_NAME`, `CREATE_TIME`, `SIGNERS`, `UN_SIGNERS`, `NEXT_SIGNER`, `NEXT_ROOM`, `REJECTER`, `REJECT_TIME`, `REJECT_REASON`, `CANCEL_LOGINNAME`, `CANCEL_REASON`, `COUNT_RESIGN_WAIT`, `COUNT_RESIGN_FAILED`, `LAST_VERSION_URL`, `LAST_JSON_VERSION_URL`, `LAST_XML_VERSION_URL`, `ATTACHMENT_COUNT`, `DOCUMENT_FILE_TYPE`. |
| `api/EmrDocument/GetViewMerge` | GET | `TREATMENT_ID` *(ID bên EMR)*, `IS_DELETE: false` | Danh sách văn bản kèm `MERGE_CODE`. |
| `api/EmrSign/GetView` | GET | `DOCUMENT_ID`, `DOCUMENT_IDs` | Chi tiết từng lượt ký / từ chối / thứ tự ký trên văn bản. |
| `api/EmrVersion/Get` | GET | `DOCUMENT_ID`, `DOCUMENT_IDs` | Lịch sử các phiên bản URL PDF/JSON/XML của văn bản. |
| `api/EmrAttachment/Get` | GET | `DOCUMENT_ID`, `DOCUMENT_IDs` | Tệp đính kèm của văn bản (`ATTACHMENT_NAME`, `URL`). |
| `api/EmrDocumentScaned/Get` | GET | `TREATMENT_CODE__EXACT` | Danh sách tài liệu scan gắn với hồ sơ (`FILE_NAME`, `URL`). |
| `api/EmrConfig/Get` | GET | `{}` | Cấu hình EMR (`EMR.EMR_SIGN.*`, `EMR.EMR_DOCUMENT.*`, ...). |
| `api/EmrDocument/DownloadFile` | POST | `EmrDocumentDownloadFileSDO` *(xem mẫu dưới)* | Trả `EmrDocumentFileSDO` chứa `Base64Data`, `Extension`. Hỗ trợ **tải lẻ** (`IsMerge: false`) và **gộp toàn bộ hồ sơ thành 1 PDF** (`IsMerge: true`). |

**Hai cách tải file PDF của văn bản EMR:**
1. **Nhanh nhất — Tải trực tiếp từ FSS (`http://10.0.0.12:1435`):**
   - Lấy `LAST_VERSION_URL` (VD: `\Upload\EMR\000001234567\<guid>.pdf`), đổi `\` thành `/`, bỏ `/` ở đầu.
   - `GET http://10.0.0.12:1435/Upload/EMR/000001234567/<guid>.pdf`
   - *(Có thể dùng `HEAD` để rà soát nhanh file có tồn tại `200 OK` hay bị mất `404` mà không cần tải nội dung.)*
   - *Không dùng `POST http://10.0.0.12:1435/api/File/Download` trực tiếp vì các tham số chuẩn JSON thường trả 400/500 trên FSS v1.7x64; chỉ cần HTTP GET đường dẫn tương đối.*
2. **Dự phòng / Gộp PDF — Qua EMR `POST http://10.0.0.12:1415/api/EmrDocument/DownloadFile`:**
   ```json
   {
     "CommonParam": {},
     "ApiData": {
       "EmrDocumentViewFilter": {
         "ID": 12345
       },
       "IsMerge": false,
       "IsView": true
     }
   }
   ```
   *(Để gộp toàn bộ hồ sơ thành 1 file PDF, thay `EmrDocumentViewFilter` thành `{"TREATMENT_CODE__EXACT": "000001234567", "IS_DELETE": false}` và đặt `"IsMerge": true`.)*
   - Giải mã `Data.Base64Data` (hoặc `Data[0].Base64Data`) → ghi byte ra `.pdf` → xác minh 4 byte đầu là `%PDF`.

---

## 4. 8 biểu mẫu PDF trọng yếu & chuẩn hóa so khớp tên

8 từ khóa mặc định đang dùng trong `HisApi.psm1` (`Get-DefaultPdfKeywords`):
1. `Phiếu khám bệnh`
2. `Giấy ra viện`
3. `Biểu mẫu khác - PTTT`
4. `Sổ biên bản hội chẩn`
5. `Trích biên bản hội chẩn`
6. `Chụp cắt lớp vi tính khớp`
7. `Chụp Xquang khớp gối`
8. `Bảng kê tổng hợp`

**Quy tắc chuẩn hóa tên (`ConvertTo-NormalizedText`)** giúp bắt đúng kể cả khi người lập mẫu viết lệch dấu/hoa-thường (VD: `Biễu` vs `Biểu`, `X-quang` vs `Xquang`):
1. Chuyển chữ thường (`ToLowerInvariant`).
2. Thay `đ` (U+0111) → `d` *(Unicode FormD không tách được `đ`)*.
3. Normalize `FormD` và loại bỏ toàn bộ `NonSpacingMark`.
4. Normalize lại `FormC`, chuẩn hóa `x[\s\-]+quang` → `xquang`, gộp khoảng trắng dư.
5. Kiểm tra chuỗi con trên cả `DOCUMENT_NAME` lẫn `DOCUMENT_TYPE_NAME`.

---

## 5. Bản đồ mã nguồn & SDK sẵn có

### 5.1. Bộ script trong workspace `c:\Users\backup\Documents\His cu\`
- [Chay_Tool_HIS.bat](file:///c:/Users/backup/Documents/His%20cu/Chay_Tool_HIS.bat): Launcher 1-click mở WinForms tool (`-ExecutionPolicy Bypass -STA -WindowStyle Hidden`).
- [config.json](file:///c:/Users/backup/Documents/His%20cu/HIS_Tool/config.json): Lưu URI server, `ApplicationCode`, `OutputDir`, `LastUsername` (không lưu mật khẩu).
- [HisApi.psm1](file:///c:/Users/backup/Documents/His%20cu/HIS_Tool/HisApi.psm1): Module lõi gọi ACS/MOS/EMR/FSS (`Connect-HisAcs`, `Disconnect-HisAcs`, `Get-HisPatientSummary`, `Get-DefaultPdfKeywords`, `Test-DocumentMatch`, `Save-HisTreatmentData`, `ConvertTo-NormalizedText`, `Format-HisTime`, `Format-TreatmentCode`, `Test-PdfFile`).
- [HisTool.ps1](file:///c:/Users/backup/Documents/His%20cu/HIS_Tool/HisTool.ps1): Giao diện WinForms tra cứu hàng loạt & tải PDF, hỗ trợ `-DryRunUI`.
- [Get-HisData.ps1](file:///c:/Users/backup/Documents/His%20cu/HIS_Tool/Get-HisData.ps1): CLI lấy thông tin & PDF theo danh sách mã hồ sơ.
- [Sync-DsCuoi.ps1](file:///c:/Users/backup/Documents/His%20cu/HIS_Tool/Sync-DsCuoi.ps1): Đọc `.xlsx` bằng `ZipFile` + `[xml]`, đối chiếu/sửa sai lệch theo HIS, tách hàng ghép, giữ nguyên định dạng/style, tải PDF vào `C:\Users\backup\Documents\data\<ten_benh_nhan>\`.
- [Export-BedRoomPatients.ps1](file:///c:/Users/backup/Documents/His%20cu/HIS_Tool/Export-BedRoomPatients.ps1): Lấy danh sách BN vào buồng nội trú, lọc trùng theo `TDL_PATIENT_CODE`, xuất `.xlsx` 2 sheet (`DS_BenhNhan_DaLoc`, `ChiTiet_LuotTrung`).
- [Export-SurgeryPatients.ps1](file:///c:/Users/backup/Documents/His%20cu/HIS_Tool/Export-SurgeryPatients.ps1): Lọc 3 nhóm phẫu thuật (`KHX`, `Nội soi`, `Thay khớp`) cho 1 tháng, xuất `.xlsx` 4 sheet.
- [Export-SurgeryPatientsMultiMonth.ps1](file:///c:/Users/backup/Documents/His%20cu/HIS_Tool/Export-SurgeryPatientsMultiMonth.ps1): Phiên bản tham số hóa (`-Month1`, `-Month2`, `-FromTime`, `-ToTime`, `-OutputPath`), xử lý an toàn `GetLView` bỏ qua phân trang, xuất `.xlsx` 6 sheet.

### 5.2. Thư viện SDK .NET gốc (nếu viết app bằng C# / .NET Framework 4.5+)
Nằm tại `c:\Users\backup\Downloads\2.51.0\2.51.0\ReferencedAssemblies\`:
- `Inventec.Token.ClientSystem.dll`, `Inventec.Token.Core.dll` (`ClientTokenManager`)
- `Inventec.Common.WebApiClient.dll`, `Inventec.Core.dll` (`ApiConsumer`, `CommonParam`, `ApiResultObject<T>`)
- `MOS.Filter.dll`, `MOS.EFMODEL.dll` (chú ý `MOS.EFMODEL.dll` có cả ở thư mục gốc `2.51.0\`)
- `EMR.URI.dll`, `EMR.Filter.dll`, `EMR.SDO.dll`, `EMR.TDO.dll`, `EMR.EFMODEL.dll`
- `Inventec.Fss.Client.dll`, `Inventec.Fss.Utility.dll`

---

## 6. Gợi ý thiết kế cho App "Rà soát hồ sơ"

### 6.1. Các nhóm luật rà soát tự động (Rule Engine) có thể dựng ngay từ API trên
1. **Rà soát thiếu chữ ký / từ chối ký / lỗi ký số (EMR):**
   - `UN_SIGNERS` khác rỗng → liệt kê đúng tài khoản còn thiếu chữ ký.
   - `NEXT_SIGNER` khác rỗng → đang tắc ở người ký nào / phòng nào (`NEXT_ROOM`).
   - `REJECTER` khác rỗng → hiển thị `REJECT_TIME`, `REJECT_REASON`.
   - `COUNT_RESIGN_FAILED > 0` hoặc `COUNT_RESIGN_WAIT > 0` → cảnh báo lỗi ký số.
   - Kiểm tra chữ ký bệnh nhân (`#@!@#<PATIENT_CODE>`) có mặt trên `Bảng kê tổng hợp` và `Phiếu công khai thuốc` chưa.
2. **Rà soát đủ bộ hồ sơ theo loại điều trị / có phẫu thuật:**
   - Mọi hồ sơ nội trú: kiểm tra đủ `Phiếu khám bệnh`, `Vỏ bệnh án hành chính`, `Giấy ra viện`, `Bảng kê tổng hợp (6556/QĐ-BYT)`.
   - Nếu `HisSereServ` có dịch vụ `PT` (`TDL_SERVICE_TYPE_ID = 11`, đã thực hiện `STT in [2,3]`): kiểm tra bắt buộc có `Biểu mẫu khác - PTTT`, `Sổ biên bản hội chẩn`, `Trích biên bản hội chẩn`, và các phiếu `CĐHA` tương ứng (VD: `Chụp cắt lớp vi tính khớp`, `Chụp Xquang khớp gối`).
3. **Rà soát toàn vẹn file PDF trên FSS:**
   - Gửi `HTTP HEAD` tới `http://10.0.0.12:1435/<LAST_VERSION_URL>` cho từng văn bản EMR → đánh dấu ngay file `404` / mất file vật lý / file `0 byte`.
4. **Rà soát đối chiếu thông tin hành chính & thời gian:**
   - Thiếu `CCCD_NUMBER`, `PHONE`/`MOBILE`, `TDL_HEIN_CARD_NUMBER` (đối với BN BHYT), `STORE_CODE`, `ICD_CODE`.
   - Kiểm tra logic thời gian: `IN_TIME <= CLINICAL_IN_TIME <= START_TIME (PT) <= OUT_TIME`, phát hiện hồ sơ quá hạn chưa ra viện (`OUT_TIME` null) hoặc chưa lưu trữ (`STORE_TIME` null).
5. **Đối chiếu chéo với bảng Excel nghiên cứu / danh sách theo dõi:**
   - So khớp tự động tên, ngày sinh, giới tính, SĐT, ngày vào/ra viện, chẩn đoán ICD giữa file Excel và MOS để phát hiện sai sót nhập tay (tương tự `Sync-DsCuoi.ps1`).

### 6.2. Môi trường máy trạm hiện tại
- OS: Windows, **PowerShell 5.1** (cần `-ExecutionPolicy Bypass` khi chạy script `.ps1`).
- **Python & Node.js:** chưa được cài trên máy trạm này (chỉ có WindowsApps stub cho Python).
- Nếu xây app chạy trực tiếp trên máy này mà không cài runtime mới: ưu tiên **PowerShell 5.1 + WinForms** (tái sử dụng thẳng `HisApi.psm1`) hoặc **C# / .NET Framework** (tham chiếu `ReferencedAssemblies`).

---

## 7. Pitfalls & Lưu ý vận hành đã gặp

1. **PowerShell 5.1 bắt buộc lưu `.ps1` / `.psm1` với UTF-8 BOM (`EF BB BF`):** nếu không có BOM, tiếng Việt trong code/label/keyword sẽ bị lỗi mã hóa (mojibake). XML bên trong `.xlsx` thì ngược lại: lưu **UTF-8 không BOM**.
2. **`Set-StrictMode -Version Latest` trong PS 5.1:**
   - JSON API có thể bỏ sót field tùy chọn → luôn truy cập qua helper `Get-SafeProp` (`$obj.PSObject.Properties[$name]`).
   - Biểu thức `$arr = if ($cond) { @($items) } else { @() }` có thể bị unwrap mảng 1 phần tử → viết `$arr = @(if ($cond) { $items })`.
   - `[Math]::Floor(...)` trả `Double`/`Decimal` → ép `[int][Math]::Floor(...)` trước khi cast `[char]`.
3. **Pagination `HisTreatmentBedRoom/GetLView`:** server bỏ qua `Start`/`Limit`, trả full tập kết quả → luôn thoát vòng lặp khi `$addedNow -eq 0`.
4. **Timeout trên `EMR` / `SDA`:** tránh quét dải ngày quá rộng hoặc gọi `EmrDocument/GetView` không kèm `TREATMENT_CODE__EXACT`/`PATIENT_CODE__EXACT`. Chia lô tối đa **50 IDs** khi truyền `TREATMENT_IDs`, `SERE_SERV_IDs`, `IDs` sang MOS.
5. **Xuất Excel bằng OpenXML thuần:** luôn lưu mã hồ sơ, mã BN, CCCD, SĐT, số thẻ BHYT dưới dạng chuỗi (`t="s"` trong `sharedStrings.xml`) để Excel không làm mất số `0` đầu hoặc đổi sang dạng khoa học (`E+11`). Kiểm tra file `.xlsx` không bị Excel khóa trước khi ghi đè; luôn sao lưu `.backup.xlsx`.
6. **Phân biệt `STT` của `HisServiceReq`:** khi rà soát PT, luôn kiểm tra `IS_NO_EXECUTE` (`null`/`0`) và `SERVICE_REQ_STT_ID` (`2` hoặc `3`) để tránh tính nhầm y lệnh đã hủy hoặc chưa thực hiện.
7. **Bảo mật:** chỉ truyền `$env:HIS_USER` / `$env:HIS_PASS` trong bộ nhớ khi chạy script tự động, không ghi mật khẩu hay `TokenCode` vào log/config/markdown, và luôn gọi `Disconnect-HisAcs` (`api/Token/Logout`) sau khi xong.
