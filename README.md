# CORE_EXCEL_ABAP - bộ core xuất Excel, không dùng UI5 để xuất

Tệp Excel luôn dựng trong ABAP. Một nguồn dữ liệu, ba đầu ra: gắn tệp lên dòng List Report, gửi mail kèm tệp, chạy job theo lịch.
Phạm vi: S/4HANA Cloud Public Edition, ABAP Cloud, RAP, OData V4, Fiori Elements.

Bản có thêm nút Print Excel trộn trên trình duyệt: `CORE_EXCEL` (bản đầy đủ, không nằm trong repo này). Hai bản trùng tên object, mỗi hệ thống chỉ cài một bản.
Không cài đè lên hệ thống đang có bản đầy đủ: bản này bỏ 3 trường của bảng `ZTB_EX_LIB_H` mà bản đầy đủ đang dùng.

## 1. Các lớp

| Thư mục | Package | Làm gì | Phụ thuộc |
|---|---|---|---|
| `0_PREREQ` | tùy dự án | Cấu trúc `ZST_DBFOOTER` | không |
| `1_ZATTACHMENT` | `ZATTACHMENT` | Kho tệp, `ZCL_ATTACHMENT_LINE` nối tệp với dòng | 0 |
| `2_Z_EXCEL_LIBRARY` | `Z_EXCEL_LIBRARY` | Kho template, `ZCL_EX_LIB_XLSX` dựng .xlsx | 0 |
| `3_Z_EMAIL_LIBRARY` | `Z_EMAIL_LIBRARY` | `ZCL_EMAIL_SENDER`, bảng người nhận | không |
| `4_Z_REPORT_LIBRARY` | `Z_REPORT_LIBRARY` | `ZCL_REPORT_OUTPUT`: app chỉ gọi lớp này | 1, 2, 3 |
| `5_SAMPLE` | `Z_REPORT_DEMO` | App mẫu 2 nút + job, danh sách là custom entity | 1 - 4 |
| `5_SAMPLE_CDS` | `Z_REPORT_DEMO` | Cùng app mẫu, danh sách là CDS view (không query provider) | 1 - 4 |
| `UI5/ZEX_LIB_TEM` | | Màn hình upload template (Fiori Elements, không có mã xuất Excel) | `ZUI_EX_LIB_O4` |

Template là dữ liệu, không đi theo transport, nên mỗi hệ thống cần một chỗ upload. `ZEX_LIB_TEM` là app UI5 duy nhất của bộ này.

## 2. Cài vào dự án mới

### Bước 1: tạo tay các kiểu dữ liệu (không có tệp mã nguồn)

| Domain | Kiểu | Giá trị cố định |
|---|---|---|
| `ZDO_ATTACHMENT` | RAWSTRING | |
| `ZDO_MODULE_OBJ` | CHAR 10 | FI, PP, QM, SP, SC, SD (sửa theo dự án) |
| `ZDO_NOTE` | SSTRING 1333, có phân biệt hoa thường | |
| `ZDO_EMAIL_ADDRESS` | CHAR 255 | |
| `ZDO_EMAIL_RCPT_TYPE` | CHAR 3 | TO, CC, BCC |

| Data element | Kiểu |
|---|---|
| `ZDE_ATTACHMENT` | domain `ZDO_ATTACHMENT` |
| `ZDE_MODULE_OBJECT` | domain `ZDO_MODULE_OBJ` |
| `ZDE_NOTE` | domain `ZDO_NOTE` |
| `ZDE_APP_ID` | CHAR 30 |
| `ZDE_DOCUMENT_ID` | CHAR 50 |
| `ZDE_EX_LIB_SHEETNAME` | CHAR 50 |
| `ZDE_EMAIL_ADDRESS` | domain `ZDO_EMAIL_ADDRESS` |
| `ZDE_EMAIL_RCPT_TYPE` | domain `ZDO_EMAIL_RCPT_TYPE` |
| `ZDE_EMAIL_SCENARIO` | CHAR 30 |
| `ZDE_EMAIL_FILTER` | CHAR 40 |
| `ZDE_EMAIL_SEQ_NO` | NUMC 3 |

Tạo thêm:
- SAP Object Type và SAP Object Node Type, cùng tên `ZATTACHMENT` (node gốc). CDS `ZR_ATTACHMENT` tham chiếu tên này.
- Authorization Object `ZAU_FUNC`, một trường `ACTVT` (01, 02, 06). Thiếu quyền này thì không tạo, sửa, xóa được template.

### Bước 2: copy mã nguồn

Trong mỗi package copy theo thứ tự: bảng, CDS, access control, BDEF, class, metadata extension, service definition.
CDS cha - con và BDEF - behavior class tham chiếu lẫn nhau: tạo đủ rồi activate cùng lúc.

Phần lõi (thư mục 0 đến 4) có 42 object.

**1. `0_PREREQ` (1)**

| Loại | Object |
|---|---|
| Structure | `ZST_DBFOOTER` |

**2. `1_ZATTACHMENT` (12)**

| Loại | Object |
|---|---|
| Bảng | `ZTB_ATTACHMENT`, `ZTB_ATTACHMENT_I`, `ZTB_ATTACH_D`, `ZTB_ATTACH_I_D` |
| CDS | `ZR_ATTACHMENT`, `ZI_ATTACHMENT_I`, `ZI_ATTACHMENT`, `ZI_ATTACHMENT_LINE` |
| Access control | `ZR_ATTACHMENT` |
| BDEF | `ZR_ATTACHMENT` |
| Class | `ZBP_R_ATTACHMENT` (có Local Types), `ZCL_ATTACHMENT_LINE` (có Test Classes) |

**3. `2_Z_EXCEL_LIBRARY` (16)**

| Loại | Object |
|---|---|
| Bảng | `ZTB_EX_LIB_H`, `ZTB_EX_LIB_I`, `ZTB_EX_LIB_H_D`, `ZTB_EX_LIB_I_D` |
| CDS | `ZI_TB_EX_LIB_H`, `ZI_TB_EX_LIB_I`, `ZC_TB_EX_LIB_H`, `ZC_TB_EX_LIB_I` |
| BDEF | `ZI_TB_EX_LIB_H`, `ZC_TB_EX_LIB_H` |
| Interface | `ZIF_EX_LIB_TYPES` |
| Class | `ZBP_I_TB_EX_LIB_H` (có Local Types), `ZCL_EX_LIB_XLSX` (có Test Classes) |
| Metadata extension | `ZC_TB_EX_LIB_H`, `ZC_TB_EX_LIB_I` |
| Service definition | `ZUI_EX_LIB_O4` |

**4. `3_Z_EMAIL_LIBRARY` (11)**

| Loại | Object |
|---|---|
| Bảng | `ZTB_BC_EMLRCPT`, `ZTB_BC_EMLRCP_D`, `ZTB_BC_EMLR_D_S` |
| CDS | `ZI_EMAILRECIPIENTSPERS_S`, `ZI_EMAILRECIPIENTSPERS` |
| Access control | `ZI_EMAILRECIPIENTSPERS` |
| BDEF | `ZI_EMAILRECIPIENTSPERS_S` |
| Class | `ZBP_I_EMAILRECIPIENTSPERS_S` (có Local Types), `ZCL_EMAIL_SENDER` (có Test Classes) |
| Metadata extension | `ZI_EMAILRECIPIENTSPERS` |
| Service definition | `ZUI_EMAILRECIPIENTSPERS` |

**5. `4_Z_REPORT_LIBRARY` (2)**

| Loại | Object |
|---|---|
| Interface | `ZIF_REPORT_OUTPUT` (tạo trước) |
| Class | `ZCL_REPORT_OUTPUT` (có Test Classes) |

**6. App mẫu: chọn một bản** (cài cả hai cũng được, tên object không trùng)

| Loại | `5_SAMPLE` (custom entity, 8) | `5_SAMPLE_CDS` (CDS view, 9) |
|---|---|---|
| CDS | `ZCE_REPORT_DEMO` | `ZI_REPORT_DEMO`, `ZR_REPORT_DEMO`, `ZC_REPORT_DEMO` |
| BDEF | `ZCE_REPORT_DEMO` | `ZR_REPORT_DEMO`, `ZC_REPORT_DEMO` |
| Class | `ZCL_REPORT_DEMO`, `ZCL_CE_REPORT_DEMO`, `ZBP_CE_REPORT_DEMO` (có Local Types), `ZCL_REPORT_DEMO_JOB` | `ZCL_REPORT_DEMO_CDS`, `ZBP_R_REPORT_DEMO` (có Local Types) |
| Metadata extension | `ZCE_REPORT_DEMO` | `ZC_REPORT_DEMO` |
| Service definition | `ZUI_REPORT_DEMO_O4` | `ZUI_REPORT_DEMO_CDS_O4` |

`5_SAMPLE_CDS` không có job riêng: chép `ZCL_REPORT_DEMO_JOB`, đổi `ZCL_REPORT_DEMO` thành `ZCL_REPORT_DEMO_CDS`.
Template `5_SAMPLE/REPORT_DEMO.xlsx` dùng chung cho cả hai bản.

Tệp `.locals_imp.abap` dán vào tab Local Types, tệp `.testclasses.abap` dán vào tab Test Classes.

### Bước 3: tạo tay các object còn lại

| Object | Loại | Trỏ tới |
|---|---|---|
| `ZUI_EX_LIB_O4`, `ZUI_EMAILRECIPIENTSPERS_O4`, `ZUI_REPORT_DEMO_O4` hoặc `ZUI_REPORT_DEMO_CDS_O4` | Service Binding, OData V4 - UI, Publish | service definition cùng bộ |
| `ZEMAILRECIPIENTSPERST` | Transport Object, bảng `ZTB_BC_EMLRCPT` | `transportRecording: notSupported`, `adaptableInProduction: true` để sửa người nhận ngay trên TEST / PRD |
| `ZEMAILRECIPIENTSPERS` | Business Configuration Maintenance Object | `ZUI_EMAILRECIPIENTSPERS_O4`, entity `EmailRecipientsPAll` |
| App upload template | deploy từ `UI5/ZEX_LIB_TEM` | app ID `z.core.exlibtem` |
| Launchpad App Descriptor, IAM App, Business Catalog | cho app template và app người nhận | IAM App của app template gồm `ZUI_EX_LIB_O4` và quyền `ZAU_FUNC` |

Không cần HTTP service nào.

## 3. Viết một app mới

Chọn khung theo cách app lấy dữ liệu:

| | Custom entity (`5_SAMPLE`) | CDS view (`5_SAMPLE_CDS`) |
|---|---|---|
| Dùng khi | Số liệu phải tính bằng ABAP | Số liệu lấy được bằng CDS |
| Lọc, sắp xếp, phân trang | Tự viết trong query provider | Hệ thống tự làm |
| Tệp lên dòng nhờ | `ZCL_ATTACHMENT_LINE=>FILL_ROWS` | Join `ZI_ATTACHMENT_LINE` trong CDS |
| Handler 2 nút, lớp báo cáo, job | Giống nhau | Giống nhau |

### 3a. Khung custom entity

Chép 5 thứ từ `5_SAMPLE` rồi đổi tên:

| Việc | Chép từ | Sửa gì |
|---|---|---|
| 3 trường tệp trên entity | `zce_report_demo.ddls` | Giữ nguyên tên `Attachment`, `Filename`, `Mimetype` |
| Action | `zce_report_demo.bdef` | Tên entity; bỏ action không dùng |
| Nút và cột | `zce_report_demo.ddlx` | Nhãn, vị trí |
| Lớp báo cáo | `zcl_report_demo` | **Phần chính**: câu SELECT, cấu trúc sheet, cấu hình |
| Handler | `zbp_ce_report_demo` (Local Types) | Tên lớp báo cáo và trường khóa |

Query provider thêm một lệnh trước `set_data`, sau khi đã phân trang:

```abap
zcl_attachment_line=>fill_rows( EXPORTING is_config = zcl_report_demo=>c_attachment
                                CHANGING  ct_rows   = lt_page ).
```

### 3b. Khung CDS view

Chép từ `5_SAMPLE_CDS` rồi đổi tên:

| Việc | Chép từ | Sửa gì |
|---|---|---|
| Số liệu danh sách | `zi_report_demo.ddls` | Thay bằng CDS báo cáo của app |
| Nối tệp vào dòng | `zr_report_demo.ddls` | Hai hằng `ModuleObject`, `AppID` và khóa dòng |
| Projection | `zc_report_demo` (ddls, bdef, ddlx) | Danh sách trường, nhãn, vị trí nút |
| Action | `zr_report_demo.bdef` | Tên entity; bỏ action không dùng |
| Handler | `zbp_r_report_demo` (Local Types) | Tên lớp báo cáo và trường khóa |
| Lớp báo cáo | `zcl_report_demo_cds` | **Phần chính**: cấu trúc sheet, cấu hình |

Khối phải có trong root view:

```abap
left outer to one join ZI_ATTACHMENT_LINE as File
  on  File.ModuleObject = 'SD'
  and File.AppID        = 'ZSD99'
  and File.DocumentId   = concat( concat( Report.CompanyCode, '|' ), Report.AccountingDocument )
```

- `ModuleObject`, `AppID` và thứ tự khóa phải trùng hằng `C_ATTACHMENT` của lớp báo cáo. Lệch thì tệp đã lưu nhưng không hiện trên dòng, không có lỗi nào báo.
- Khóa một trường: ghi thẳng tên trường, không cần `concat`.
- Khóa kiểu CHAR, NUMC, DATS. Kiểu số phải đổi sang chữ ở cả hai phía cho giống nhau.
- Dùng join, không dùng association: CDS không cho association có `concat` trong điều kiện được đọc ngay trong view đó.
- Không join thẳng `ZI_ATTACHMENT`: kho có thể còn nhiều tệp cùng mã, dòng sẽ bị nhân lên. `ZI_ATTACHMENT_LINE` chỉ trả tệp mới nhất.
- Root view không được có GROUP BY (cột tệp là RAWSTRING): để GROUP BY ở view dưới, như `ZI_REPORT_DEMO`.
- Job: chép `zcl_report_demo_job`, đổi tên lớp báo cáo.

App đã là BO managed có bảng riêng: giữ BO đó, thêm 2 action, thêm join trên vào root view. Riêng gửi mail cần thêm `with additional save` trong BDEF, và gọi `send_queued` trong `save_modified` thay cho `save`.
[Unverified] Cách managed mới qua kiểm cú pháp BDEF, chưa có app mẫu.

### 3c. Phần chung

Lớp báo cáo cài `ZIF_REPORT_OUTPUT` với hai method bắt buộc:

- `get_config`: mã template, tiền tố tên tệp, tiêu đề, kịch bản mail, log, khóa của dòng.
- `get_sheets`: mỗi phần tử một sheet. `line_id` là mã dòng, các sheet cùng `line_id` vào chung một tệp khi gắn lên dòng.

Mỗi kênh gọi một method của `ZCL_REPORT_OUTPUT`:

| Kênh | Method |
|---|---|
| Nút "Gắn tệp" | `attach_to_lines`, người dùng bấm tên tệp trên dòng để tải về |
| Nút "Gửi mail" | `get_mail`, `queue_mail`; saver gọi `send_queued` và `clear_queue` |
| Application Job | `run_job`; xem trước không gửi: `preview` |
| Việc khác (lưu, gửi qua API) | `get_file` |

Hai nút khai bằng annotation trong metadata extension. `manifest.json` của app không cần thư viện hay custom action nào để xuất Excel.

Dữ liệu mỗi hệ thống phải tự khai, không đi theo transport:
- Template `.xlsx` upload trong app Excel Library, `excel_id` tối đa 12 ký tự. Tag viết camelCase: `country_name` thành `${table:lines.countryName}`.
- Người nhận mail theo kịch bản. Cột Giá trị lọc để trống là dùng cho mọi hệ thống, hoặc điền mã tenant (vd `MY123456`).

### 3d. Bảng có dòng cha - con, gộp ô

Tag chỉ có hai cấp `mảng.trường`, không có bảng lồng bảng. Cha và con trải vào cùng một bảng phẳng `lines`, tag vẫn là `${table:lines.nationality}`.
App mẫu có đủ ba cách, cùng một câu SELECT, xem method `build_group_sheets`:

| Sheet mẫu | Trình bày | Tag | Trong ABAP |
|---|---|---|---|
| `TPL_DEMO` | Bảng thường | `${table:lines.no}` | Mỗi phần tử một dòng |
| `TPL_PARENT` | Dòng cha, các con nằm dưới | `${rowType:PARENT}${table:lines.currency}` và `${rowType:CHILD}${table:lines.no}` | Thêm một dòng `row_type = 'PARENT'` trước các dòng `'CHILD'` |
| `TPL_MERGE` | Ô cha gộp dọc bên trái | `${table:lines.currency\|merge}` | Giá trị của cha lặp lại trên mọi dòng con |

- Con của cùng một cha phải đứng liền nhau: sắp theo khóa cha trước, khóa con sau.
- Các dòng mẫu trong template phải nằm liền nhau, dòng thường xen giữa sẽ bị bỏ.
- Gộp ngang trên dòng mẫu (như `A5:D5` của `TPL_PARENT`) được lặp lại theo từng dòng kết quả.
- `|merge` so theo chữ: hai cha khác nhau nhưng cùng tên và nằm liền nhau sẽ gộp chung. Khi đó đưa mã cha vào cùng ô.
- Mỗi sheet một bảng. Cần hai bảng thì tách hai sheet.

### 3e. Cột ngày

Khai trường kiểu ngày (`d` hoặc data element ngày) trong cấu trúc dữ liệu, tag đứng một mình trong ô: `${table:lines.postingDate}` hoặc `${docDate}`. Ô kết quả là ngày Excel thật, lọc, sắp xếp và tính được.

```abap
BEGIN OF ty_line,
  posting_date TYPE d,        " ngày Excel thật
  period_text  TYPE string,   " chữ, giữ nguyên như app ghi
END OF ty_line.
```

- Muốn hiện `dd/mm/yyyy`: đặt định dạng ngày cho ô chứa tag trong template. Ô chưa có định dạng ngày thì dùng ngày ngắn theo máy người mở (có máy chỉ hiện 2 số năm).
- Font, màu, viền của ô mẫu giữ nguyên.
- Ngày trống thành ô trống. Ngày trước 01/03/1900, ngày sai lịch, hoặc tag ngày đứng chung với chữ thì ghi chữ `YYYY-MM-DD`.
- Cột hẹp quá Excel hiện `####`: nới cột trong template.

## 4. Kiểm sau khi cài

1. Chạy Unit Test (Ctrl+Shift+F10) cho `ZCL_ATTACHMENT_LINE`, `ZCL_EX_LIB_XLSX`, `ZCL_EMAIL_SENDER`, `ZCL_REPORT_OUTPUT`.
2. Upload `5_SAMPLE/REPORT_DEMO.xlsx` vào app Excel Library với mã `REPORT_DEMO`.
3. Mở Preview của `ZUI_REPORT_DEMO_O4`, chọn 2 dòng, bấm "Gắn tệp": mỗi dòng có một tệp, tải về mở được, trong tệp có 3 sheet (danh sách, cha - con, gộp ô).
4. Bấm lại "Gắn tệp" cho một dòng: dòng đó vẫn chỉ có một tệp, là tệp mới.
5. Tải lại trang: tệp vẫn còn trên dòng.
6. Khai người nhận kịch bản `REPORT_DEMO`, bấm "Gửi mail", kiểm hộp thư. F9 `ZCL_REPORT_DEMO_JOB` để xem trước mà không gửi.

## 5. Giới hạn cần biết

- Tệp trên dòng là bản chụp lúc bấm nút, số liệu đổi thì phải bấm lại.
- Khóa dòng ghép tối đa 50 ký tự; dài hơn thì báo lỗi, không cắt bớt.
- Tệp đính kèm mail tối đa 25 MB mỗi email.
- Mã vạch và QR để trống; template có Table, biểu đồ, ghi chú hoặc pivot thì báo lỗi.
- Trong action không COMMIT; phần lưu do RAP làm.
- Không có màn hình xem toàn bộ kho tệp. Cần thì lấy thêm `ZC_ATTACHMENT*`, `ZBP_C_ATTACHMENT`, `ZUI_ATTACHMENT_O4` và app `UI5/ZATTACHMENT` từ bản đầy đủ.

## 6. Khác bản đầy đủ

| Phần | Bỏ |
|---|---|
| UI5 | `ZEX_LIB_CORE` (Print Excel), app `ZATTACHMENT` |
| `1_ZATTACHMENT` | Lớp màn hình kho tệp: `ZC_ATTACHMENT`, `ZC_ATTACHMENT_I`, `ZBP_C_ATTACHMENT`, `ZUI_ATTACHMENT_O4` |
| `2_Z_EXCEL_LIBRARY` | `ZABS_EX_LIB_ACTION_INPUT`, `ZABS_EX_LIB_ACTION_RETURN`, `ZCL_EX_LIB_UTILS`, `ZCL_IB_EX_LIB_*` và 2 HTTP service; method `to_json`, `build_action_return`; 3 trường "Save to Attachment" của template |
| `4_Z_REPORT_LIBRARY` | Method `get_print_payload` |
| `5_SAMPLE` | Action `printExcel` |

## 7. Tình trạng ngày 29/12/2026

- Tách từ `CORE_EXCEL`: `ZCL_EX_LIB_XLSX` bỏ 2 method trên và đổi kiểu của `iv_excel_id`.
- Khác bản đầy đủ từ 29/12/2026: trường ngày thành ngày Excel thật (mục 3e), `|merge` tìm nhị phân thay vì quét cả bảng. Bản đầy đủ vẫn ghi ngày dạng chữ.
- `ZI_ATTACHMENT_LINE` và `5_SAMPLE_CDS` là phần mới. Logic chọn tệp mới nhất đã chạy thử bằng SQL (chỉ đọc) trên một kho tệp đang dùng thật: mỗi mã dòng ra đúng một tệp, là tệp mới nhất.
- Đã qua kiểm cú pháp trên một hệ thống S/4HANA Cloud Public Edition, không lưu. Riêng 2 bảng `ZTB_EX_LIB_H`, `ZTB_EX_LIB_H_D` và CDS `ZI_TB_EX_LIB_H` chưa kiểm được trọn vẹn, vì hệ thống đó đang chạy bản đầy đủ dùng các trường đã bỏ.
- `ZCL_EX_LIB_XLSX` đã chạy ngoài hệ thống SAP, bằng bộ chuyển ABAP sang JavaScript (abaplint transpiler + open-abap): 8/8 unit test đạt; template mẫu 3 sheet với 249 quốc gia và một template đủ kiểu định dạng ngày đều mở được bằng Excel 16.
- Đo gộp ô cũng trên bộ chạy đó, một cột `|merge`: 8.000 dòng từ 16,8 giây còn 7,8 giây, tệp ra giống hệt. Thời gian trên ABAP thật chưa đo.
- [Unverified] Chưa cài vào hệ thống trống nào, chưa chạy unit test trên SAP, chưa bấm nút thật, chưa deploy app upload template với app ID mới.
