"! Excel Library - dựng tệp .xlsx trong ABAP từ template
"! KietNT21/29.12.2026 - bản không dùng thư viện UI5: chạy trong action, job nền, email như nhau.
"! Template là bản mới nhất trong ZI_TB_EX_LIB_I, dữ liệu kiểu zif_ex_lib_types=>tt_sheets:
"!   ls_file = create_file( excel_id, lt_sheets, tên tệp )
"! Cách trộn:
"! - mỗi phần tử it_sheets một sheet, chép từ template_sheet (trống = sheet đầu); bỏ mọi sheet mẫu;
"! - ${tag}: trường của data (tên camelCase); kết quả dạng số -> ô số, trừ mã có số 0 đầu (02);
"! - ${table:mảng.trường}: nhân dòng mẫu theo bảng; ô chỉ có một tag giữ kiểu (trường số -> ô số);
"! - trường kiểu ngày (D), tag đứng một mình trong ô -> ngày Excel thật (lọc, sắp xếp, tính được):
"!   ô template có sẵn định dạng ngày thì giữ, chưa có thì dùng ngày ngắn theo máy người mở;
"!   tag ngày lẫn chữ, ngày trước 01/03/1900 -> chữ YYYY-MM-DD;
"! - ${rowType:X} + trường ROW_TYPE: nhiều dòng mẫu theo loại dòng; |merge: gộp dọc ô cùng giá trị;
"! - merge ngang của dòng mẫu nhân theo dòng; merge, định dạng có điều kiện, vùng in, ảnh tĩnh,
"!   autoFilter, data validation nằm dưới bảng dời theo bảng;
"! - ${image:trường}: vẽ ảnh (data URI / Base64 của trường header) phủ ô hoặc vùng merge bắt đầu
"!   ở ô đó; ảnh giống nhau dùng chung một tệp.
"! Giới hạn:
"! - mã vạch, QR để ô trống (chưa vẽ);
"! - Named range cấp workbook bị bỏ (có thể trỏ tới sheet mẫu đã xóa);
"! - công thức giữ nguyên chữ, không dời tham chiếu, Excel tính lại khi mở;
"! - sheet mẫu có Table, biểu đồ, ghi chú, pivot: báo lỗi.
CLASS zcl_ex_lib_xlsx DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.
    " Tệp .xlsx dựng trong ABAP; error khác rỗng = không dựng được (content rỗng)
    TYPES:
      BEGIN OF ty_file,
        content   TYPE xstring,
        filename  TYPE string,
        mime_type TYPE string,
        error     TYPE string,
      END OF ty_file.

    CONSTANTS c_mime_type TYPE string
      VALUE `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`.

    "! Tệp .xlsx từ template mới nhất của iv_excel_id; tên tệp trống = EXCELID_Export.xlsx
    CLASS-METHODS create_file
      IMPORTING iv_excel_id    TYPE zi_tb_ex_lib_i-excelid
                it_sheets      TYPE zif_ex_lib_types=>tt_sheets
                iv_filename    TYPE csequence OPTIONAL
      RETURNING VALUE(rs_file) TYPE ty_file.

    "! Trộn một template có sẵn (không đọc DB); ev_error khác rỗng = không dựng được
    CLASS-METHODS render
      IMPORTING iv_template TYPE xstring
                it_sheets   TYPE zif_ex_lib_types=>tt_sheets
      EXPORTING ev_content  TYPE xstring
                ev_error    TYPE string.

    "! Tên sheet Excel hợp lệ: bỏ ký tự cấm, tối đa 31 ký tự,
    "! không trùng it_used (không phân biệt hoa thường) - trùng thì thêm _2, _3...
    CLASS-METHODS to_sheet_name
      IMPORTING iv_name        TYPE csequence
                it_used        TYPE string_table
      RETURNING VALUE(rv_name) TYPE string.

  PROTECTED SECTION.
  PRIVATE SECTION.
    " Một chuỗi của sharedStrings / inlineStr
    TYPES:
      BEGIN OF ty_string,
        text TYPE string, " chữ thuần, đã bỏ escape
        rich TYPE string, " XML các đoạn r khi ô là rich text, trống nếu chữ thường
      END OF ty_string,
      tt_strings TYPE STANDARD TABLE OF ty_string WITH EMPTY KEY.

    " Một sheet có sẵn trong template
    TYPES:
      BEGIN OF ty_template,
        name        TYPE string,       " tên sheet, đã bỏ escape
        sheet_id    TYPE string,
        position    TYPE i,            " thứ tự từ 0 trong sheets = localSheetId của Named range
        worksheet   TYPE abap_boolean, " khác chartsheet
        element     TYPE string,       " thẻ sheet trong workbook.xml
        rel_element TYPE string,       " thẻ Relationship trong workbook.xml.rels
        path        TYPE string,       " vd xl/worksheets/sheet1.xml
        rels_path   TYPE string,
        xml         TYPE string,
        rels        TYPE string,
      END OF ty_template,
      tt_templates TYPE STANDARD TABLE OF ty_template WITH EMPTY KEY.

    " Khối dòng mẫu của bảng trong một sheet kết quả
    TYPES:
      BEGIN OF ty_block,
        first TYPE i, " dòng mẫu đầu; 0 = sheet không có bảng
        last  TYPE i, " dòng mẫu cuối
        delta TYPE i, " số dòng các phần phía dưới khối bị dời (âm = dời lên)
      END OF ty_block.

    TYPES:
      BEGIN OF ty_context,
        header TYPE REF TO data, " data của sheet
        line   TYPE REF TO data, " dòng bảng; chưa bound = ô ngoài bảng
      END OF ty_context.

    TYPES:
      BEGIN OF ty_row,
        row TYPE i,
        xml TYPE string,
      END OF ty_row,
      tt_rows TYPE STANDARD TABLE OF ty_row WITH EMPTY KEY.

    " Dòng mẫu theo loại dòng (${rowType:X}; không có = DEFAULT)
    TYPES:
      BEGIN OF ty_row_template,
        level TYPE string,
        row   TYPE i,
        xml   TYPE string,
      END OF ty_row_template,
      tt_row_templates TYPE STANDARD TABLE OF ty_row_template WITH EMPTY KEY.

    " Merge ngang nằm trên một dòng mẫu
    TYPES:
      BEGIN OF ty_row_merge,
        row  TYPE i,
        col1 TYPE string,
        col2 TYPE string,
      END OF ty_row_merge,
      tt_row_merges TYPE STANDARD TABLE OF ty_row_merge WITH EMPTY KEY.

    " Giá trị ô có |merge của từng dòng sinh ra
    TYPES:
      BEGIN OF ty_merge_value,
        column TYPE string,
        row    TYPE i,
        value  TYPE string,
      END OF ty_merge_value,
      tt_merge_values TYPE STANDARD TABLE OF ty_merge_value WITH EMPTY KEY.

    " >>> BEGIN KietNT21/30.11.2026/Add - ảnh ${image:..}
    " Ảnh cần vẽ của một sheet: ô chứa tag (đã dời dòng) + vị trí neo tính từ 0 như xdr:from / xdr:to
    TYPES:
      BEGIN OF ty_image,
        column   TYPE string,
        row      TYPE i,
        value    TYPE string, " data URI hoặc Base64 thuần (coi là PNG)
        from_col TYPE i,
        from_row TYPE i,
        to_col   TYPE i,
        to_row   TYPE i,
      END OF ty_image,
      tt_images TYPE STANDARD TABLE OF ty_image WITH EMPTY KEY.

    " Tệp ảnh đã ghi vào xl/media, theo giá trị (logo lặp ở mọi sheet chỉ ghi một lần)
    TYPES:
      BEGIN OF ty_media,
        value TYPE string,
        path  TYPE string,
      END OF ty_media,
      tt_media TYPE STANDARD TABLE OF ty_media WITH EMPTY KEY.

    " Ô đầu của vùng merge -> ô cuối, để ảnh phủ cả vùng
    TYPES:
      BEGIN OF ty_merge_area,
        start TYPE string,
        col2  TYPE string,
        row2  TYPE i,
      END OF ty_merge_area,
      tt_merge_areas TYPE STANDARD TABLE OF ty_merge_area WITH EMPTY KEY.
    " <<< END KietNT21/30.11.2026/Add

    " >>> BEGIN KietNT21/29.12.2026/Add - ngày Excel thật
    " Style của ô trong template -> style cùng hình thức có định dạng ngày
    TYPES:
      BEGIN OF ty_date_style,
        style      TYPE string, " trống = ô không khai style (style 0)
        date_style TYPE string, " trống = không dựng được, ô ghi chữ
      END OF ty_date_style,
      tt_date_styles TYPE STANDARD TABLE OF ty_date_style WITH EMPTY KEY.

    " styles.xml dùng chung cho mọi sheet kết quả
    TYPES:
      BEGIN OF ty_styles,
        xml         TYPE string,
        epoch       TYPE d,            " ngày ứng với số 0 của workbook
        changed     TYPE abap_boolean, " có thêm style -> ghi lại vào tệp
        date_styles TYPE tt_date_styles,
      END OF ty_styles.
    " <<< END KietNT21/29.12.2026/Add

    TYPES:
      BEGIN OF ty_component_name,
        type  TYPE string,
        camel TYPE string,
        name  TYPE string,
      END OF ty_component_name,
      tt_component_names TYPE HASHED TABLE OF ty_component_name WITH UNIQUE KEY type camel.

    CONSTANTS:
      BEGIN OF c_part,
        content_types  TYPE string VALUE `[Content_Types].xml`,
        workbook       TYPE string VALUE `xl/workbook.xml`,
        workbook_rels  TYPE string VALUE `xl/_rels/workbook.xml.rels`,
        shared_strings TYPE string VALUE `xl/sharedStrings.xml`,
        styles         TYPE string VALUE `xl/styles.xml`, " KietNT21/29.12.2026/Add
      END OF c_part.
    CONSTANTS c_rel_worksheet TYPE string
      VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`.
    CONSTANTS c_ct_worksheet TYPE string
      VALUE `application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml`.
    CONSTANTS c_level_default TYPE string VALUE `DEFAULT`.
    " Tag như ExcelExportHelper.js
    CONSTANTS c_tag_any TYPE string
      VALUE `\$\{(?:table:[a-zA-Z0-9_]+\.([a-zA-Z0-9_]+)(?:\|merge)?|([a-zA-Z0-9_]+))\}`.
    CONSTANTS c_tag_table TYPE string
      VALUE `\$\{table:([a-zA-Z0-9_]+)\.([a-zA-Z0-9_]+)(\|merge)?\}`.
    CONSTANTS c_tag_table_only TYPE string
      VALUE `^\s*\$\{table:[a-zA-Z0-9_]+\.([a-zA-Z0-9_]+)(\|merge)?\}\s*$`.
    " >>> BEGIN KietNT21/29.12.2026/Add - ngày Excel thật
    CONSTANTS c_tag_header_only TYPE string VALUE `^\s*\$\{([a-zA-Z0-9_]+)\}\s*$`.
    " Ngày ngắn có sẵn của Excel, hiện theo thiết lập vùng của máy mở tệp
    CONSTANTS c_format_short_date TYPE string VALUE `14`.
    " Excel coi 1900 là năm nhuận: số ngày chỉ khớp lịch từ 01/03/1900
    CONSTANTS c_first_excel_date TYPE d VALUE '19000301'.
    " <<< END KietNT21/29.12.2026/Add
    CONSTANTS c_sheet_ref TYPE string
      VALUE `('(?:[^']|'')+'|[^\s'!,()=+\-*/&^<>;:"{}\[\]]+)!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?\d+:\$?\d+|\$?[A-Z]{1,3}:\$?[A-Z]{1,3})`.
    CONSTANTS c_tag_row_type TYPE string VALUE `(?i)\$\{(?:rowType|row_type):([a-zA-Z0-9_]+)\}`.
    CONSTANTS c_tag_barcode TYPE string VALUE `\$\{[a-zA-Z0-9_]+\|(?:barcode|qrcode|datamatrix)\}`.
    " >>> BEGIN KietNT21/30.11.2026/Add - ảnh ${image:..}
    CONSTANTS c_tag_image TYPE string VALUE `\$\{image:([a-zA-Z0-9_]+)\}`.
    CONSTANTS c_rel_drawing TYPE string
      VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing`.
    CONSTANTS c_rel_image TYPE string
      VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`.
    CONSTANTS c_ct_drawing TYPE string
      VALUE `application/vnd.openxmlformats-officedocument.drawing+xml`.
    CONSTANTS c_ns_relationships TYPE string
      VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships`.
    CONSTANTS c_ns_package_rels TYPE string
      VALUE `http://schemas.openxmlformats.org/package/2006/relationships`.
    CONSTANTS c_ns_xdr TYPE string
      VALUE `http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing`.
    CONSTANTS c_ns_a TYPE string
      VALUE `http://schemas.openxmlformats.org/drawingml/2006/main`.
    CONSTANTS c_drawing_rel_id TYPE string VALUE `rIdExLibDrawing`.
    " <<< END KietNT21/30.11.2026/Add

    " Tên trường camelCase -> component, theo kiểu dữ liệu (tránh dò RTTI cho mỗi ô)
    CLASS-DATA gt_component_names TYPE tt_component_names.

    CLASS-METHODS read_template
      IMPORTING iv_excel_id        TYPE zi_tb_ex_lib_i-excelid
      RETURNING VALUE(rv_template) TYPE xstring.

    CLASS-METHODS parse_templates
      IMPORTING io_zip              TYPE REF TO cl_abap_zip
                iv_workbook         TYPE string
                iv_rels             TYPE string
      RETURNING VALUE(rt_templates) TYPE tt_templates.

    "! Sheet mẫu theo tên; tên trống = sheet có sheetId 1
    CLASS-METHODS find_template
      IMPORTING it_templates       TYPE tt_templates
                iv_name            TYPE csequence
      RETURNING VALUE(rs_template) TYPE ty_template.

    "! XML một sheet kết quả: điền tag, nhân dòng mẫu, dời phần phía dưới
    CLASS-METHODS fill_sheet
      IMPORTING iv_xml     TYPE string
                it_strings TYPE tt_strings
                ir_data    TYPE REF TO data
                iv_first   TYPE abap_boolean
      EXPORTING ev_xml     TYPE string
                es_block   TYPE ty_block
                et_images  TYPE tt_images " KietNT21/30.11.2026/Add
      CHANGING  cs_styles  TYPE ty_styles. " KietNT21/29.12.2026/Add

    CLASS-METHODS fill_row
      IMPORTING iv_row          TYPE string
                iv_new_row      TYPE i
                it_strings      TYPE tt_strings
                is_context      TYPE ty_context
                iv_generated    TYPE abap_boolean
      EXPORTING ev_xml          TYPE string
      CHANGING  ct_merge_values TYPE tt_merge_values
                ct_images       TYPE tt_images " KietNT21/30.11.2026/Add
                cs_styles       TYPE ty_styles. " KietNT21/29.12.2026/Add

    CLASS-METHODS fill_cell
      IMPORTING iv_cell         TYPE string
                iv_new_row      TYPE i
                it_strings      TYPE tt_strings
                is_context      TYPE ty_context
                iv_generated    TYPE abap_boolean
      EXPORTING ev_cell         TYPE string
      CHANGING  ct_merge_values TYPE tt_merge_values
                ct_images       TYPE tt_images " KietNT21/30.11.2026/Add
                cs_styles       TYPE ty_styles. " KietNT21/29.12.2026/Add

    " >>> BEGIN KietNT21/30.11.2026/Add - ảnh ${image:..}
    "! Vị trí neo của ảnh: ô chứa tag -> hết ô đó, hoặc hết vùng merge bắt đầu ở ô đó
    CLASS-METHODS set_image_anchors
      IMPORTING it_merges TYPE string_table
      CHANGING  ct_images TYPE tt_images.

    "! Vẽ ảnh vào sheet kết quả: tệp ảnh (xl/media), hình vẽ (xl/drawings) và các liên kết.
    "! Sheet đã có hình vẽ (ảnh tĩnh chép từ mẫu): nối thêm vào hình vẽ đó
    CLASS-METHODS add_images
      IMPORTING io_zip        TYPE REF TO cl_abap_zip
                iv_sheet_part TYPE string
                iv_index      TYPE i
                it_images     TYPE tt_images
      CHANGING  cv_sheet_xml  TYPE string
                cv_sheet_rels TYPE string
                cv_types      TYPE string
                ct_media      TYPE tt_media.

    "! Tệp ảnh trong xl/media cho một giá trị; trống = giá trị không giải được (bỏ ảnh)
    CLASS-METHODS media_part
      IMPORTING io_zip   TYPE REF TO cl_abap_zip
                iv_value TYPE string
      EXPORTING ev_path  TYPE string
      CHANGING  cv_types TYPE string
                ct_media TYPE tt_media.

    "! Một ảnh trong hình vẽ (xdr:twoCellAnchor), tự khai báo namespace để nối được vào hình vẽ có sẵn
    CLASS-METHODS picture_anchor
      IMPORTING is_image      TYPE ty_image
                iv_shape_id   TYPE i
                iv_rel_id     TYPE string
      RETURNING VALUE(rv_xml) TYPE string.

    "! Cột Excel -> số thứ tự từ 0 (A = 0, Z = 25, AA = 26)
    CLASS-METHODS column_index
      IMPORTING iv_column       TYPE string
      RETURNING VALUE(rv_index) TYPE i.
    " <<< END KietNT21/30.11.2026/Add

    "! Chép phần riêng của sheet mẫu (printerSettings, hình vẽ) cho sheet kết quả thứ iv_index
    CLASS-METHODS copy_sheet_parts
      IMPORTING io_zip      TYPE REF TO cl_abap_zip
                is_template TYPE ty_template
                iv_index    TYPE i
                is_block    TYPE ty_block
      EXPORTING ev_rels     TYPE string
                ev_error    TYPE string
      CHANGING  cv_types    TYPE string.

    CLASS-METHODS copy_drawing
      IMPORTING io_zip      TYPE REF TO cl_abap_zip
                is_template TYPE ty_template
                iv_source   TYPE string
                iv_target   TYPE string
                is_block    TYPE ty_block
      EXPORTING ev_error    TYPE string.

    CLASS-METHODS delete_template
      IMPORTING io_zip      TYPE REF TO cl_abap_zip
                is_template TYPE ty_template
      CHANGING  cv_types    TYPE string.

    "! Named range cục bộ của sheet mẫu (vùng in, dòng lặp khi in...) cho sheet kết quả
    CLASS-METHODS local_names
      IMPORTING iv_workbook     TYPE string
                is_template     TYPE ty_template
                iv_name         TYPE string
                iv_position     TYPE i
                is_block        TYPE ty_block
      RETURNING VALUE(rv_names) TYPE string.

    CLASS-METHODS rename_sheet_refs
      IMPORTING iv_formula        TYPE string
                iv_old            TYPE string
                iv_new            TYPE string
                is_block          TYPE ty_block
      RETURNING VALUE(rv_formula) TYPE string.

    CLASS-METHODS cell_string
      IMPORTING iv_cell          TYPE string
                it_strings       TYPE tt_strings
      RETURNING VALUE(rs_string) TYPE ty_string.

    CLASS-METHODS parse_shared_strings
      IMPORTING iv_xml            TYPE string
      RETURNING VALUE(rt_strings) TYPE tt_strings.

    CLASS-METHODS parse_string
      IMPORTING iv_inner         TYPE string
      RETURNING VALUE(rs_string) TYPE ty_string.

    "! Thay ${tag} (data của sheet) và ${table:mảng.trường} (dòng bảng)
    CLASS-METHODS substitute
      IMPORTING iv_template    TYPE string
                is_context     TYPE ty_context
      RETURNING VALUE(rv_text) TYPE string.

    "! Rich text: thay tag trong từng đoạn chữ, giữ định dạng từng đoạn
    CLASS-METHODS substitute_rich
      IMPORTING iv_rich        TYPE string
                is_context     TYPE ty_context
      RETURNING VALUE(rv_rich) TYPE string.

    "! Component có tên camelCase iv_camel_name của cấu trúc ir_data (chưa bound = không có)
    CLASS-METHODS component_ref
      IMPORTING ir_data         TYPE REF TO data
                iv_camel_name   TYPE string
      RETURNING VALUE(rr_value) TYPE REF TO data.

    "! Giá trị đơn thành chữ (ngày, giờ, boolean theo value_text); bảng / cấu trúc -> trống
    CLASS-METHODS value_text
      IMPORTING ir_value       TYPE REF TO data
      RETURNING VALUE(rv_text) TYPE string.

    "! Ô từ tag đứng một mình: số -> ô số, ngày -> ngày Excel, boolean -> ô TRUE/FALSE, còn lại chữ
    CLASS-METHODS typed_cell
      IMPORTING iv_reference   TYPE string
                iv_style       TYPE string
                ir_value       TYPE REF TO data
      CHANGING  cs_styles      TYPE ty_styles " KietNT21/29.12.2026/Add
      RETURNING VALUE(rv_cell) TYPE string.

    " >>> BEGIN KietNT21/29.12.2026/Add - ngày Excel thật
    CLASS-METHODS is_date_value
      IMPORTING ir_value          TYPE REF TO data
      RETURNING VALUE(rv_is_date) TYPE abap_boolean.

    "! Style ghi ngày thay cho iv_style: style đã là định dạng ngày thì giữ, chưa thì thêm bản sao
    "! có định dạng ngày ngắn (font, màu, viền không đổi); trống = template không có style này
    CLASS-METHODS date_style
      IMPORTING iv_style        TYPE string
      CHANGING  cs_styles       TYPE ty_styles
      RETURNING VALUE(rv_style) TYPE string.

    "! Định dạng số iv_format_id hiện ngày (chỉ có giờ thì không tính)
    CLASS-METHODS is_date_format
      IMPORTING iv_styles         TYPE string
                iv_format_id      TYPE string
      RETURNING VALUE(rv_is_date) TYPE abap_boolean.
    " <<< END KietNT21/29.12.2026/Add

    CLASS-METHODS text_cell
      IMPORTING iv_reference   TYPE string
                iv_style       TYPE string
                iv_text        TYPE string
      RETURNING VALUE(rv_cell) TYPE string.

    CLASS-METHODS number_cell
      IMPORTING iv_reference   TYPE string
                iv_style       TYPE string
                iv_number      TYPE string
      RETURNING VALUE(rv_cell) TYPE string.

    "! Dòng sinh từ dòng mẫu: shared / array formula không còn hợp lệ -> công thức thường
    CLASS-METHODS unshare_formula
      IMPORTING iv_cell        TYPE string
      RETURNING VALUE(rv_cell) TYPE string.

    CLASS-METHODS item_level
      IMPORTING ir_item         TYPE REF TO data
      RETURNING VALUE(rv_level) TYPE string.

    CLASS-METHODS is_number
      IMPORTING iv_text             TYPE string
      RETURNING VALUE(rv_is_number) TYPE abap_boolean.

    CLASS-METHODS normalize_number
      IMPORTING iv_text        TYPE string
      RETURNING VALUE(rv_text) TYPE string.

    CLASS-METHODS is_numeric_type
      IMPORTING io_type              TYPE REF TO cl_abap_typedescr
      RETURNING VALUE(rv_is_numeric) TYPE abap_boolean.

    CLASS-METHODS is_boolean_type
      IMPORTING io_type              TYPE REF TO cl_abap_typedescr
      RETURNING VALUE(rv_is_boolean) TYPE abap_boolean.

    "! Tên trường trong tag: PROJECT_NAME -> projectName
    CLASS-METHODS camel_case
      IMPORTING iv_name        TYPE csequence
      RETURNING VALUE(rv_name) TYPE string.

    "! Dòng sau khối dòng mẫu dời theo delta
    CLASS-METHODS shift_row
      IMPORTING iv_row        TYPE i
                is_block      TYPE ty_block
      RETURNING VALUE(rv_row) TYPE i.

    "! Vùng chạm khối dòng mẫu: nới dòng cuối; vùng phía dưới: dời cả vùng
    CLASS-METHODS shift_rows
      IMPORTING is_block TYPE ty_block
      CHANGING  cv_min   TYPE i
                cv_max   TYPE i.

    "! A1, A1:B2, $A$1:$B$2, $9:$9 theo shift_rows; dạng khác giữ nguyên
    CLASS-METHODS shift_range
      IMPORTING iv_range        TYPE string
                is_block        TYPE ty_block
      RETURNING VALUE(rv_range) TYPE string.

    "! Danh sách vùng cách nhau bởi dấu cách (sqref)
    CLASS-METHODS shift_sqref
      IMPORTING iv_sqref        TYPE string
                is_block        TYPE ty_block
      RETURNING VALUE(rv_sqref) TYPE string.

    "! Dời thuộc tính iv_attribute của mọi thẻ khớp iv_pattern
    CLASS-METHODS shift_attributes
      IMPORTING iv_xml        TYPE string
                iv_pattern    TYPE string
                iv_attribute  TYPE string
                is_block      TYPE ty_block
      RETURNING VALUE(rv_xml) TYPE string.

    "! Vị trí ảnh (xdr:row, tính từ 0) phía dưới khối dòng mẫu dời theo
    CLASS-METHODS shift_anchors
      IMPORTING iv_xml        TYPE string
                is_block      TYPE ty_block
      RETURNING VALUE(rv_xml) TYPE string.

    CLASS-METHODS split_range
      IMPORTING iv_range TYPE string
      EXPORTING ev_col1  TYPE string
                ev_row1  TYPE i
                ev_col2  TYPE string
                ev_row2  TYPE i.

    "! Chèn iv_insert trước thẻ đứng sau đầu tiên có trong XML (đúng thứ tự phần tử của chuẩn)
    CLASS-METHODS insert_before
      IMPORTING iv_xml        TYPE string
                iv_insert     TYPE string
                it_followers  TYPE string_table
      RETURNING VALUE(rv_xml) TYPE string.

    CLASS-METHODS content_type_of
      IMPORTING iv_types       TYPE string
                iv_part        TYPE string
      RETURNING VALUE(rv_type) TYPE string.

    CLASS-METHODS add_override
      IMPORTING iv_types        TYPE string
                iv_part         TYPE string
                iv_content_type TYPE string
      RETURNING VALUE(rv_types) TYPE string.

    CLASS-METHODS remove_override
      IMPORTING iv_types        TYPE string
                iv_part         TYPE string
      RETURNING VALUE(rv_types) TYPE string.

    "! Giá trị thuộc tính iv_name trong thẻ mở đầu tiên của iv_element
    CLASS-METHODS get_attribute
      IMPORTING iv_element      TYPE string
                iv_name         TYPE string
      RETURNING VALUE(rv_value) TYPE string.

    "! Đường dẫn trong gói zip của Target tương đối so với phần iv_base_part
    CLASS-METHODS resolve_path
      IMPORTING iv_base_part   TYPE string
                iv_target      TYPE string
      RETURNING VALUE(rv_path) TYPE string.

    "! xl/worksheets/sheet1.xml -> xl/worksheets/_rels/sheet1.xml.rels
    CLASS-METHODS rels_path_of
      IMPORTING iv_part        TYPE string
      RETURNING VALUE(rv_path) TYPE string.

    CLASS-METHODS last_segment
      IMPORTING iv_text           TYPE string
                iv_separator      TYPE string
      RETURNING VALUE(rv_segment) TYPE string.

    CLASS-METHODS trim
      IMPORTING iv_text        TYPE string
      RETURNING VALUE(rv_text) TYPE string.

    CLASS-METHODS remove_row_type
      IMPORTING iv_text        TYPE string
      RETURNING VALUE(rv_text) TYPE string.

    "! Chữ cho XML: bỏ ký tự điều khiển XML không cho phép, escape
    CLASS-METHODS xml_text
      IMPORTING iv_text        TYPE string
      RETURNING VALUE(rv_text) TYPE string.

    CLASS-METHODS unescape_xml
      IMPORTING iv_text        TYPE string
      RETURNING VALUE(rv_text) TYPE string.

    CLASS-METHODS read_part
      IMPORTING io_zip         TYPE REF TO cl_abap_zip
                iv_name        TYPE string
      RETURNING VALUE(rv_text) TYPE string.

    CLASS-METHODS write_part
      IMPORTING io_zip  TYPE REF TO cl_abap_zip
                iv_name TYPE string
                iv_text TYPE string.

    CLASS-METHODS copy_part
      IMPORTING io_zip    TYPE REF TO cl_abap_zip
                iv_source TYPE string
                iv_target TYPE string.

    CLASS-METHODS delete_part
      IMPORTING io_zip  TYPE REF TO cl_abap_zip
                iv_name TYPE string.

ENDCLASS.



CLASS ZCL_EX_LIB_XLSX IMPLEMENTATION.


  METHOD create_file.
    rs_file-mime_type = c_mime_type.
    rs_file-filename  = COND #( WHEN iv_filename IS NOT INITIAL
                                THEN iv_filename
                                ELSE |{ iv_excel_id }_Export.xlsx| ).

    IF it_sheets IS INITIAL.
      rs_file-error = `Không có dữ liệu để xuất Excel`.
      RETURN.
    ENDIF.

    DATA(lv_template) = read_template( iv_excel_id ).
    IF lv_template IS INITIAL.
      rs_file-error = |Chưa upload template { iv_excel_id } trong app Excel Library|.
      RETURN.
    ENDIF.

    TRY.
        render( EXPORTING iv_template = lv_template
                          it_sheets   = it_sheets
                IMPORTING ev_content  = rs_file-content
                          ev_error    = DATA(lv_error) ).
        IF lv_error IS NOT INITIAL.
          rs_file-error = |Template { iv_excel_id }: { lv_error }|.
        ENDIF.
      CATCH cx_root INTO DATA(lx_error).
        rs_file-error = |Lỗi dựng tệp Excel từ template { iv_excel_id }: { lx_error->get_text( ) }|.
    ENDTRY.
    IF rs_file-error IS NOT INITIAL.
      CLEAR rs_file-content.
    ENDIF.
  ENDMETHOD.


  METHOD render.
    DATA lt_used_names TYPE string_table.
    DATA lv_sheets     TYPE string.
    DATA lv_rels_new   TYPE string.
    DATA lv_names      TYPE string.
    DATA lv_formulas   TYPE abap_boolean.
    DATA lt_media      TYPE tt_media. " KietNT21/30.11.2026/Add - tệp ảnh dùng chung giữa các sheet
    DATA ls_styles     TYPE ty_styles. " KietNT21/29.12.2026/Add - style ngày dùng chung giữa các sheet

    CLEAR: ev_content, ev_error.

    IF it_sheets IS INITIAL.
      ev_error = `không có sheet nào để xuất`.
      RETURN.
    ENDIF.

    DATA(lo_zip) = NEW cl_abap_zip( ).
    lo_zip->load( EXPORTING  zip    = iv_template
                  EXCEPTIONS OTHERS = 1 ).
    IF sy-subrc <> 0.
      ev_error = `không phải tệp .xlsx hợp lệ`.
      RETURN.
    ENDIF.

    DATA(lv_workbook)   = read_part( io_zip = lo_zip iv_name = c_part-workbook ).
    DATA(lv_rels)       = read_part( io_zip = lo_zip iv_name = c_part-workbook_rels ).
    DATA(lv_types)      = read_part( io_zip = lo_zip iv_name = c_part-content_types ).
    DATA(lt_strings)    = parse_shared_strings( read_part( io_zip = lo_zip iv_name = c_part-shared_strings ) ).
    DATA(lv_old_sheets) = match( val = lv_workbook pcre = `(?s)<sheets>.*?</sheets>` occ = 1 ).
    DATA(lt_templates)  = parse_templates( io_zip      = lo_zip
                                           iv_workbook = lv_workbook
                                           iv_rels     = lv_rels ).
    IF lv_old_sheets IS INITIAL OR NOT line_exists( lt_templates[ worksheet = abap_true ] ).
      ev_error = `cấu trúc workbook không như mong đợi`.
      RETURN.
    ENDIF.

    " >>> BEGIN KietNT21/29.12.2026/Add - ngày Excel = số ngày tính từ mốc của workbook (1900 hoặc 1904)
    ls_styles-xml   = read_part( io_zip = lo_zip iv_name = c_part-styles ).
    ls_styles-epoch = COND #( WHEN find( val  = lv_workbook
                                         pcre = `<workbookPr\b[^>]*\sdate1904="(?:1|true)"` ) >= 0
                              THEN '19040101'
                              ELSE '18991230' ).
    " <<< END KietNT21/29.12.2026/Add

    LOOP AT it_sheets INTO DATA(ls_sheet).
      DATA(lv_index) = sy-tabix.

      DATA(ls_template) = find_template( it_templates = lt_templates
                                         iv_name      = ls_sheet-template_sheet ).
      IF ls_template IS INITIAL.
        ev_error = |không tìm thấy sheet mẫu "{ ls_sheet-template_sheet }"|.
        RETURN.
      ENDIF.

      " Tên trống -> Data_<thứ tự>
      DATA(lv_name) = to_sheet_name( iv_name = COND string( WHEN ls_sheet-sheet_name IS INITIAL
                                                            THEN |Data_{ lv_index }|
                                                            ELSE ls_sheet-sheet_name )
                                     it_used = lt_used_names ).
      APPEND lv_name TO lt_used_names.

      fill_sheet( EXPORTING iv_xml     = ls_template-xml
                            it_strings = lt_strings
                            ir_data    = ls_sheet-data
                            iv_first   = xsdbool( lv_index = 1 )
                  IMPORTING ev_xml     = DATA(lv_sheet_xml)
                            es_block   = DATA(ls_block)
                            et_images  = DATA(lt_images) " KietNT21/30.11.2026/Add
                  CHANGING  cs_styles  = ls_styles ). " KietNT21/29.12.2026/Add

      copy_sheet_parts( EXPORTING io_zip      = lo_zip
                                  is_template = ls_template
                                  iv_index    = lv_index
                                  is_block    = ls_block
                        IMPORTING ev_rels     = DATA(lv_sheet_rels)
                                  ev_error    = ev_error
                        CHANGING  cv_types    = lv_types ).
      IF ev_error IS NOT INITIAL.
        RETURN.
      ENDIF.

      DATA(lv_part) = |xl/worksheets/exlib_sheet{ lv_index }.xml|.
      " >>> BEGIN KietNT21/30.11.2026/Add - ${image:..}: vẽ ảnh sau khi đã chép hình vẽ của sheet mẫu
      IF lt_images IS NOT INITIAL.
        add_images( EXPORTING io_zip        = lo_zip
                              iv_sheet_part = lv_part
                              iv_index      = lv_index
                              it_images     = lt_images
                    CHANGING  cv_sheet_xml  = lv_sheet_xml
                              cv_sheet_rels = lv_sheet_rels
                              cv_types      = lv_types
                              ct_media      = lt_media ).
      ENDIF.
      " <<< END KietNT21/30.11.2026/Add
      write_part( io_zip = lo_zip iv_name = lv_part iv_text = lv_sheet_xml ).
      IF lv_sheet_rels IS NOT INITIAL.
        write_part( io_zip = lo_zip iv_name = rels_path_of( lv_part ) iv_text = lv_sheet_rels ).
      ENDIF.
      IF find( val = lv_sheet_xml pcre = `<f[\s>/]` ) >= 0.
        lv_formulas = abap_true.
      ENDIF.

      lv_sheets   = lv_sheets &&
                    |<sheet name="{ escape( val = lv_name format = cl_abap_format=>e_xml_attr ) }"| &&
                    | sheetId="{ lv_index }" r:id="rIdExLib{ lv_index }"/>|.
      lv_rels_new = lv_rels_new &&
                    |<Relationship Id="rIdExLib{ lv_index }" Type="{ c_rel_worksheet }"| &&
                    | Target="worksheets/exlib_sheet{ lv_index }.xml"/>|.
      lv_types    = add_override( iv_types        = lv_types
                                  iv_part         = lv_part
                                  iv_content_type = c_ct_worksheet ).
      lv_names    = lv_names && local_names( iv_workbook = lv_workbook
                                             is_template = ls_template
                                             iv_name     = lv_name
                                             iv_position = lv_index - 1
                                             is_block    = ls_block ).
    ENDLOOP.

    " Bỏ mọi sheet có sẵn trong template
    LOOP AT lt_templates INTO ls_template.
      delete_template( EXPORTING io_zip      = lo_zip
                                 is_template = ls_template
                       CHANGING  cv_types    = lv_types ).
      IF ls_template-rel_element IS NOT INITIAL.
        lv_rels = replace( val = lv_rels sub = ls_template-rel_element with = `` ).
      ENDIF.
    ENDLOOP.

    " calcChain trỏ tới sheet cũ theo thứ tự -> bỏ, Excel tự dựng lại
    DATA(lv_calc_rel) = match( val = lv_rels pcre = `<Relationship\b[^>]*/calcChain"[^>]*/>` occ = 1 ).
    IF lv_calc_rel IS NOT INITIAL.
      DATA(lv_calc_part) = resolve_path( iv_base_part = c_part-workbook
                                         iv_target    = get_attribute( iv_element = lv_calc_rel
                                                                       iv_name    = `Target` ) ).
      delete_part( io_zip = lo_zip iv_name = lv_calc_part ).
      lv_types = remove_override( iv_types = lv_types iv_part = lv_calc_part ).
      lv_rels  = replace( val = lv_rels sub = lv_calc_rel with = `` ).
    ENDIF.
    lv_rels = replace( val = lv_rels sub = `</Relationships>` with = lv_rels_new && `</Relationships>` ).

    lv_workbook = replace( val = lv_workbook sub = lv_old_sheets with = `<sheets>` && lv_sheets && `</sheets>` ).
    " >>> BEGIN KietNT21/11.12.2026/Fix - r:id của <sheet> cần namespace r trên gốc workbook
    "     (template openpyxl khai xmlns:r trên từng <sheet>; thay <sheets> làm mất khai báo -> tệp không mở được)
    DATA(lv_wb_root) = match( val = lv_workbook pcre = `<workbook\b[^>]*>` occ = 1 ).
    IF lv_wb_root IS NOT INITIAL AND find( val = lv_wb_root sub = ` xmlns:r=` ) < 0.
      lv_workbook = replace( val  = lv_workbook
                             sub  = lv_wb_root
                             with = replace( val  = lv_wb_root
                                             sub  = `<workbook`
                                             with = |<workbook xmlns:r="{ c_ns_relationships }"| ) ).
    ENDIF.
    " <<< END KietNT21/11.12.2026/Fix
    " Named range cấp workbook có thể trỏ tới sheet mẫu đã xóa -> bỏ; tên cục bộ đã dựng lại
    lv_workbook = replace( val  = lv_workbook
                           pcre = `(?s)<definedNames\s*/>|<definedNames>.*?</definedNames>`
                           with = ``
                           occ  = 0 ).
    IF lv_names IS NOT INITIAL.
      lv_workbook = insert_before( iv_xml       = lv_workbook
                                   iv_insert    = |<definedNames>{ lv_names }</definedNames>|
                                   it_followers = VALUE #( ( `<calcPr` ) ( `<oleSize` )
                                                           ( `<customWorkbookViews` ) ( `<pivotCaches` )
                                                           ( `<smartTagPr` ) ( `<smartTagTypes` )
                                                           ( `<webPublishing` ) ( `<fileRecoveryPr` )
                                                           ( `<webPublishObjects` ) ( `<extLst` )
                                                           ( `</workbook>` ) ) ).
    ENDIF.
    " Sheet đang mở theo vị trí cũ có thể vượt số sheet mới -> về sheet đầu
    lv_workbook = replace( val = lv_workbook pcre = `\s(?:activeTab|firstSheet)="\d+"` with = `` occ = 0 ).
    " Công thức không tự dời tham chiếu -> Excel tính lại khi mở
    IF lv_formulas = abap_true.
      DATA(lv_calc_pr) = match( val = lv_workbook pcre = `<calcPr\b[^>]*>` occ = 1 ).
      IF lv_calc_pr IS INITIAL.
        lv_workbook = insert_before( iv_xml       = lv_workbook
                                     iv_insert    = `<calcPr fullCalcOnLoad="1"/>`
                                     it_followers = VALUE #( ( `<oleSize` ) ( `<customWorkbookViews` )
                                                             ( `<pivotCaches` ) ( `<smartTagPr` )
                                                             ( `<smartTagTypes` ) ( `<webPublishing` )
                                                             ( `<fileRecoveryPr` ) ( `<webPublishObjects` )
                                                             ( `<extLst` ) ( `</workbook>` ) ) ).
      ELSEIF find( val = lv_calc_pr sub = `fullCalcOnLoad=` ) < 0.
        lv_workbook = replace( val  = lv_workbook
                               sub  = lv_calc_pr
                               with = replace( val = lv_calc_pr sub = `<calcPr` with = `<calcPr fullCalcOnLoad="1"` ) ).
      ENDIF.
    ENDIF.

    write_part( io_zip = lo_zip iv_name = c_part-workbook      iv_text = lv_workbook ).
    write_part( io_zip = lo_zip iv_name = c_part-workbook_rels iv_text = lv_rels ).
    write_part( io_zip = lo_zip iv_name = c_part-content_types iv_text = lv_types ).
    " >>> BEGIN KietNT21/29.12.2026/Add
    IF ls_styles-changed = abap_true.
      write_part( io_zip = lo_zip iv_name = c_part-styles iv_text = ls_styles-xml ).
    ENDIF.
    " <<< END KietNT21/29.12.2026/Add

    ev_content = lo_zip->save( ).
  ENDMETHOD.


  METHOD to_sheet_name.
    " Excel: không có \ / ? * [ ] :, không bắt đầu / kết thúc bằng ', tối đa 31 ký tự
    DATA(lv_base) = replace( val = trim( CONV string( iv_name ) ) pcre = `[\\/?*\[\]:]` with = `_` occ = 0 ).
    lv_base = replace( val = lv_base pcre = `^'+|'+$` with = `` occ = 0 ).
    IF lv_base IS INITIAL.
      lv_base = `Sheet`.
    ENDIF.
    DATA(lt_used) = VALUE string_table( FOR lv_used IN it_used ( to_upper( lv_used ) ) ).

    rv_name = substring( val = lv_base len = nmin( val1 = strlen( lv_base ) val2 = 31 ) ).
    DATA(lv_suffix) = 1.
    WHILE line_exists( lt_used[ table_line = to_upper( rv_name ) ] ).
      lv_suffix = lv_suffix + 1.
      DATA(lv_tail) = |_{ lv_suffix }|.
      rv_name = substring( val = lv_base len = nmin( val1 = strlen( lv_base ) val2 = 31 - strlen( lv_tail ) ) ) &&
                lv_tail.
    ENDWHILE.
  ENDMETHOD.


  METHOD read_template.
    " Bản mới nhất của template
    SELECT SINGLE FROM zi_tb_ex_lib_i
      FIELDS filecontent
      WHERE excelid = @iv_excel_id
        AND version = ( SELECT MAX( version ) FROM zi_tb_ex_lib_i WHERE excelid = @iv_excel_id )
      INTO @rv_template.
  ENDMETHOD.


  METHOD parse_templates.
    DATA(lv_sheets) = match( val = iv_workbook pcre = `(?s)<sheets>.*?</sheets>` occ = 1 ).
    FIND ALL OCCURRENCES OF PCRE `<sheet\b[^>]*/>` IN lv_sheets RESULTS DATA(lt_matches).

    LOOP AT lt_matches INTO DATA(ls_match).
      DATA(lv_position) = sy-tabix - 1.
      DATA(lv_element)  = substring( val = lv_sheets off = ls_match-offset len = ls_match-length ).
      DATA(lv_rel_id)   = get_attribute( iv_element = lv_element iv_name = `r:id` ).
      DATA(lv_rel)      = COND string( WHEN lv_rel_id IS NOT INITIAL
                                       THEN match( val  = iv_rels
                                                   pcre = `<Relationship\b[^>]*\sId="` && lv_rel_id && `"[^>]*/>`
                                                   occ  = 1 ) ).
      DATA(lv_path)     = COND string( WHEN lv_rel IS NOT INITIAL
                                       THEN resolve_path( iv_base_part = c_part-workbook
                                                          iv_target    = get_attribute( iv_element = lv_rel
                                                                                        iv_name    = `Target` ) ) ).
      DATA(ls_template) = VALUE ty_template(
        name        = unescape_xml( get_attribute( iv_element = lv_element iv_name = `name` ) )
        sheet_id    = get_attribute( iv_element = lv_element iv_name = `sheetId` )
        position    = lv_position
        worksheet   = xsdbool( find( val = lv_rel sub = `/worksheet"` ) >= 0 )
        element     = lv_element
        rel_element = lv_rel
        path        = lv_path ).
      IF ls_template-path IS NOT INITIAL.
        ls_template-rels_path = rels_path_of( ls_template-path ).
        ls_template-xml       = read_part( io_zip = io_zip iv_name = ls_template-path ).
        ls_template-rels      = read_part( io_zip = io_zip iv_name = ls_template-rels_path ).
      ENDIF.
      IF ls_template-xml IS INITIAL.
        ls_template-worksheet = abap_false.
      ENDIF.
      APPEND ls_template TO rt_templates.
    ENDLOOP.
  ENDMETHOD.


  METHOD find_template.
    DATA(lv_name) = trim( CONV string( iv_name ) ).

    IF lv_name IS INITIAL.
      rs_template = VALUE #( it_templates[ sheet_id = `1` worksheet = abap_true ] OPTIONAL ).
      IF rs_template IS INITIAL.
        rs_template = VALUE #( it_templates[ worksheet = abap_true ] OPTIONAL ).
      ENDIF.
      RETURN.
    ENDIF.

    rs_template = VALUE #( it_templates[ name = lv_name worksheet = abap_true ] OPTIONAL ).
    IF rs_template IS NOT INITIAL.
      RETURN.
    ENDIF.
    " Không phân biệt hoa thường (tên sheet mẫu trong dữ liệu có thể là chữ hoa)
    LOOP AT it_templates INTO DATA(ls_template) WHERE worksheet = abap_true.
      IF to_upper( ls_template-name ) = to_upper( lv_name ).
        rs_template = ls_template.
        RETURN.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.


  METHOD fill_sheet.
    DATA lt_rows          TYPE tt_rows.
    DATA lt_row_templates TYPE tt_row_templates.
    DATA lt_row_merges    TYPE tt_row_merges.
    DATA lt_merge_values  TYPE tt_merge_values.
    DATA lt_merges        TYPE string_table.
    DATA lt_columns       TYPE string_table.
    DATA lv_rows_new      TYPE string.
    DATA lv_row_xml       TYPE string.
    DATA lv_array         TYPE string.
    DATA lr_items         TYPE REF TO data.
    DATA lr_item          TYPE REF TO data.
    FIELD-SYMBOLS <lt_items> TYPE ANY TABLE.

    CLEAR: ev_xml, es_block, et_images.

    FIND FIRST OCCURRENCE OF PCRE `(?s)<sheetData>(.*?)</sheetData>` IN iv_xml
      MATCH OFFSET DATA(lv_offset) MATCH LENGTH DATA(lv_length) SUBMATCHES DATA(lv_rows).
    IF sy-subrc <> 0.
      " Sheet không có ô (sheetData rỗng)
      ev_xml = iv_xml.
      lv_offset = -1.
    ENDIF.

    " 1. Dòng của sheet mẫu; dòng mẫu của bảng có ${table:...} hoặc ${rowType:...}
    FIND ALL OCCURRENCES OF PCRE `(?s)<row\b[^>]*/>|<row\b[^>]*>.*?</row>` IN lv_rows RESULTS DATA(lt_matches).
    LOOP AT lt_matches INTO DATA(ls_match).
      lv_row_xml = substring( val = lv_rows off = ls_match-offset len = ls_match-length ).
      DATA(lv_row_no) = CONV i( get_attribute( iv_element = lv_row_xml iv_name = `r` ) ).
      APPEND VALUE #( row = lv_row_no xml = lv_row_xml ) TO lt_rows.

      DATA(lv_level)    = c_level_default.
      DATA(lv_is_table) = abap_false.
      FIND ALL OCCURRENCES OF PCRE `(?s)<c\b[^>]*/>|<c\b[^>]*>.*?</c>` IN lv_row_xml RESULTS DATA(lt_cells).
      LOOP AT lt_cells INTO DATA(ls_cell).
        DATA(lv_text) = cell_string( iv_cell    = substring( val = lv_row_xml
                                                             off = ls_cell-offset
                                                             len = ls_cell-length )
                                     it_strings = it_strings )-text.
        FIND FIRST OCCURRENCE OF PCRE c_tag_row_type IN lv_text SUBMATCHES DATA(lv_row_type).
        IF sy-subrc = 0.
          lv_level    = to_upper( lv_row_type ).
          lv_is_table = abap_true.
        ENDIF.
        FIND FIRST OCCURRENCE OF PCRE c_tag_table IN lv_text SUBMATCHES DATA(lv_array_name).
        IF sy-subrc = 0.
          lv_is_table = abap_true.
          lv_array    = lv_array_name.
        ENDIF.
      ENDLOOP.

      IF lv_is_table = abap_true.
        IF es_block-first = 0.
          es_block-first = lv_row_no.
        ENDIF.
        es_block-last = lv_row_no.
        " Cùng loại dòng: dòng mẫu sau thay dòng trước
        DELETE lt_row_templates WHERE level = lv_level.
        APPEND VALUE #( level = lv_level row = lv_row_no xml = lv_row_xml ) TO lt_row_templates.
      ENDIF.
    ENDLOOP.

    " 2. Bảng dữ liệu: component camelCase = tên mảng trong tag; không có bảng = 0 dòng
    IF es_block-first > 0.
      lr_items = component_ref( ir_data = ir_data iv_camel_name = lv_array ).
      IF lr_items IS BOUND AND
         cl_abap_typedescr=>describe_by_data_ref( lr_items )->kind = cl_abap_typedescr=>kind_table.
        ASSIGN lr_items->* TO <lt_items>.
      ENDIF.
      es_block-delta = COND i( WHEN <lt_items> IS ASSIGNED THEN lines( <lt_items> ) ) -
                       ( es_block-last - es_block-first + 1 ).
    ENDIF.

    " 3. Merge: phía trên giữ, phía dưới dời; merge ngang trên dòng mẫu nhân theo dòng; còn lại bỏ
    DATA(lv_merge_cells) = match( val  = iv_xml
                                  pcre = `(?s)<mergeCells\b[^>]*/>|<mergeCells\b[^>]*>.*?</mergeCells>`
                                  occ  = 1 ).
    FIND ALL OCCURRENCES OF PCRE `<mergeCell\b[^>]*/>` IN lv_merge_cells RESULTS DATA(lt_merge_matches).
    LOOP AT lt_merge_matches INTO DATA(ls_merge_match).
      DATA(lv_ref) = get_attribute( iv_element = substring( val = lv_merge_cells
                                                            off = ls_merge_match-offset
                                                            len = ls_merge_match-length )
                                    iv_name    = `ref` ).
      split_range( EXPORTING iv_range = lv_ref
                   IMPORTING ev_col1  = DATA(lv_col1)
                             ev_row1  = DATA(lv_row1)
                             ev_col2  = DATA(lv_col2)
                             ev_row2  = DATA(lv_row2) ).
      IF lv_col1 IS INITIAL.
        CONTINUE.
      ELSEIF es_block-first = 0 OR lv_row2 < es_block-first.
        APPEND lv_ref TO lt_merges.
      ELSEIF lv_row1 > es_block-last.
        APPEND |{ lv_col1 }{ lv_row1 + es_block-delta }:{ lv_col2 }{ lv_row2 + es_block-delta }| TO lt_merges.
      ELSEIF lv_row1 = lv_row2.
        APPEND VALUE #( row = lv_row1 col1 = lv_col1 col2 = lv_col2 ) TO lt_row_merges.
      ENDIF.
    ENDLOOP.

    " 4. Dòng mới: phía trên giữ số dòng, khối dòng mẫu thay bằng một dòng / phần tử, phía dưới dời
    DATA(lv_generated) = 0.
    LOOP AT lt_rows INTO DATA(ls_row).
      IF es_block-first > 0 AND ls_row-row >= es_block-first AND ls_row-row <= es_block-last.
        IF ls_row-row = es_block-first AND <lt_items> IS ASSIGNED.
          LOOP AT <lt_items> REFERENCE INTO lr_item.
            DATA(lv_target) = es_block-first + lv_generated.
            lv_generated = lv_generated + 1.
            DATA(lv_item_level) = item_level( lr_item ).
            READ TABLE lt_row_templates INTO DATA(ls_row_template) WITH KEY level = lv_item_level.
            IF sy-subrc <> 0.
              READ TABLE lt_row_templates INTO ls_row_template WITH KEY level = c_level_default.
            ENDIF.
            IF sy-subrc <> 0.
              " Loại dòng không có dòng mẫu: dòng trống
              lv_rows_new = lv_rows_new && |<row r="{ lv_target }"/>|.
              CONTINUE.
            ENDIF.
            fill_row( EXPORTING iv_row          = ls_row_template-xml
                                iv_new_row      = lv_target
                                it_strings      = it_strings
                                is_context      = VALUE #( header = ir_data line = lr_item )
                                iv_generated    = abap_true
                      IMPORTING ev_xml          = lv_row_xml
                      CHANGING  ct_merge_values = lt_merge_values
                                ct_images       = et_images " KietNT21/30.11.2026/Add
                                cs_styles       = cs_styles ). " KietNT21/29.12.2026/Add
            lv_rows_new = lv_rows_new && lv_row_xml.
            LOOP AT lt_row_merges INTO DATA(ls_row_merge) WHERE row = ls_row_template-row.
              APPEND |{ ls_row_merge-col1 }{ lv_target }:{ ls_row_merge-col2 }{ lv_target }| TO lt_merges.
            ENDLOOP.
          ENDLOOP.
        ENDIF.
        CONTINUE.
      ENDIF.

      fill_row( EXPORTING iv_row          = ls_row-xml
                          iv_new_row      = shift_row( iv_row = ls_row-row is_block = es_block )
                          it_strings      = it_strings
                          is_context      = VALUE #( header = ir_data )
                          iv_generated    = abap_false
                IMPORTING ev_xml          = lv_row_xml
                CHANGING  ct_merge_values = lt_merge_values
                          ct_images       = et_images " KietNT21/30.11.2026/Add
                          cs_styles       = cs_styles ). " KietNT21/29.12.2026/Add
      lv_rows_new = lv_rows_new && lv_row_xml.
    ENDLOOP.

    " 5. |merge: gộp dọc các ô liền nhau cùng giá trị trong bảng (cả ô trống)
    SORT lt_merge_values BY row column. " KietNT21/29.12.2026/Add - tìm nhị phân, bảng nhiều dòng không chậm
    LOOP AT lt_merge_values INTO DATA(ls_merge_value).
      IF NOT line_exists( lt_columns[ table_line = ls_merge_value-column ] ).
        APPEND ls_merge_value-column TO lt_columns.
      ENDIF.
    ENDLOOP.
    LOOP AT lt_columns INTO DATA(lv_column).
      DATA(lv_start) = 0.
      DATA(lv_start_value) = ``.
      DO lv_generated + 1 TIMES.
        DATA(lv_step)    = sy-index.
        DATA(lv_current) = es_block-first + lv_step - 1.
        " Dòng không có ô |merge ở cột này (loại dòng khác) và điểm cuối: giá trị riêng, ngắt nhóm
        DATA(lv_value) = |\n#{ lv_current }|.
        IF lv_step <= lv_generated.
          READ TABLE lt_merge_values INTO DATA(ls_found)
               WITH KEY row = lv_current column = lv_column BINARY SEARCH. " KietNT21/29.12.2026/Fix
          IF sy-subrc = 0.
            lv_value = ls_found-value.
          ENDIF.
        ENDIF.
        IF lv_step = 1.
          lv_start       = lv_current.
          lv_start_value = lv_value.
        ELSEIF lv_value <> lv_start_value.
          IF lv_current - 1 > lv_start AND find( val = lv_start_value sub = |\n#| ) <> 0.
            APPEND |{ lv_column }{ lv_start }:{ lv_column }{ lv_current - 1 }| TO lt_merges.
          ENDIF.
          lv_start       = lv_current.
          lv_start_value = lv_value.
        ENDIF.
      ENDDO.
    ENDLOOP.

    " >>> BEGIN KietNT21/30.11.2026/Add - ảnh phủ ô / vùng merge cuối cùng (merge đã dời theo bảng)
    IF et_images IS NOT INITIAL.
      set_image_anchors( EXPORTING it_merges = lt_merges
                         CHANGING  ct_images = et_images ).
    ENDIF.
    " <<< END KietNT21/30.11.2026/Add

    IF lv_offset >= 0.
      ev_xml = substring( val = iv_xml len = lv_offset ) &&
               `<sheetData>` && lv_rows_new && `</sheetData>` &&
               substring( val = iv_xml off = lv_offset + lv_length ).
    ENDIF.

    DATA(lv_merges_xml) = ``.
    IF lt_merges IS NOT INITIAL.
      lv_merges_xml = |<mergeCells count="{ lines( lt_merges ) }">| &&
                      concat_lines_of( VALUE string_table( FOR lv_merge IN lt_merges
                                                           ( |<mergeCell ref="{ lv_merge }"/>| ) ) ) &&
                      `</mergeCells>`.
    ENDIF.
    IF lv_merge_cells IS NOT INITIAL.
      ev_xml = replace( val = ev_xml sub = lv_merge_cells with = lv_merges_xml ).
    ELSEIF lv_merges_xml IS NOT INITIAL.
      ev_xml = insert_before( iv_xml       = ev_xml
                              iv_insert    = lv_merges_xml
                              it_followers = VALUE #( ( `<phoneticPr` ) ( `<conditionalFormatting` )
                                                      ( `<dataValidations` ) ( `<hyperlinks` )
                                                      ( `<printOptions` ) ( `<pageMargins` )
                                                      ( `<pageSetup` ) ( `<headerFooter` )
                                                      ( `<rowBreaks` ) ( `<colBreaks` )
                                                      ( `<customProperties` ) ( `<cellWatches` )
                                                      ( `<ignoredErrors` ) ( `<smartTags` )
                                                      ( `<drawing` ) ( `<legacyDrawing` ) ( `<picture` )
                                                      ( `<oleObjects` ) ( `<controls` )
                                                      ( `<webPublishItems` ) ( `<tableParts` )
                                                      ( `<extLst` ) ( `</worksheet>` ) ) ).
    ENDIF.

    " 6. Vùng phía dưới / chạm khối dòng mẫu dời theo bảng
    IF es_block-first > 0 AND es_block-delta <> 0.
      ev_xml = shift_attributes( iv_xml       = ev_xml
                                 iv_pattern   = `<conditionalFormatting\b[^>]*>`
                                 iv_attribute = `sqref`
                                 is_block     = es_block ).
      ev_xml = shift_attributes( iv_xml       = ev_xml
                                 iv_pattern   = `<dataValidation\b[^>]*>`
                                 iv_attribute = `sqref`
                                 is_block     = es_block ).
      ev_xml = shift_attributes( iv_xml       = ev_xml
                                 iv_pattern   = `<hyperlink\b[^>]*>`
                                 iv_attribute = `ref`
                                 is_block     = es_block ).
      ev_xml = shift_attributes( iv_xml       = ev_xml
                                 iv_pattern   = `<autoFilter\b[^>]*>`
                                 iv_attribute = `ref`
                                 is_block     = es_block ).
      ev_xml = shift_attributes( iv_xml       = ev_xml
                                 iv_pattern   = `<f\b[^>]*>`
                                 iv_attribute = `ref`
                                 is_block     = es_block ).
    ENDIF.

    " dimension tùy chọn trong chuẩn -> bỏ để Excel tự tính vùng dữ liệu
    ev_xml = replace( val = ev_xml pcre = `<dimension\b[^>]*/>` with = `` occ = 1 ).
    " Chỉ sheet đầu được chọn, các sheet sau không bị nhóm cùng sheet đầu
    IF iv_first = abap_false.
      ev_xml = replace( val = ev_xml sub = ` tabSelected="1"` with = `` occ = 0 ).
    ENDIF.
  ENDMETHOD.


  METHOD fill_row.
    CLEAR ev_xml.

    DATA(lv_start) = match( val = iv_row pcre = `^<row\b[^>]*>` occ = 1 ).
    ev_xml = replace( val = lv_start pcre = `\sr="\d+"` with = | r="{ iv_new_row }"| occ = 1 ).
    " Dòng rỗng <row .../>
    IF strlen( lv_start ) = strlen( iv_row ).
      RETURN.
    ENDIF.

    FIND ALL OCCURRENCES OF PCRE `(?s)<c\b[^>]*/>|<c\b[^>]*>.*?</c>` IN iv_row RESULTS DATA(lt_cells).
    LOOP AT lt_cells INTO DATA(ls_cell).
      fill_cell( EXPORTING iv_cell         = substring( val = iv_row off = ls_cell-offset len = ls_cell-length )
                           iv_new_row      = iv_new_row
                           it_strings      = it_strings
                           is_context      = is_context
                           iv_generated    = iv_generated
                 IMPORTING ev_cell         = DATA(lv_cell)
                 CHANGING  ct_merge_values = ct_merge_values
                           ct_images       = ct_images " KietNT21/30.11.2026/Add
                           cs_styles       = cs_styles ). " KietNT21/29.12.2026/Add
      ev_xml = ev_xml && lv_cell.
    ENDLOOP.
    ev_xml = ev_xml && `</row>`.
  ENDMETHOD.


  METHOD fill_cell.
    CLEAR ev_cell.

    DATA(lv_old_ref) = get_attribute( iv_element = iv_cell iv_name = `r` ).
    DATA(lv_column)  = match( val = lv_old_ref pcre = `^[A-Z]+` occ = 1 ).
    DATA(lv_new_ref) = lv_column && |{ iv_new_row }|.
    DATA(lv_style)   = get_attribute( iv_element = iv_cell iv_name = `s` ).
    DATA(ls_string)  = cell_string( iv_cell = iv_cell it_strings = it_strings ).

    " Ô không có tag: giữ nguyên, chỉ đổi số dòng
    IF find( val = ls_string-text sub = `${` ) < 0.
      ev_cell = replace( val = iv_cell sub = | r="{ lv_old_ref }"| with = | r="{ lv_new_ref }"| ).
      IF iv_generated = abap_true.
        ev_cell = unshare_formula( ev_cell ).
      ENDIF.
      RETURN.
    ENDIF.

    " Ảnh / mã vạch / QR: ô trống (giữ style); mã vạch / QR bản ABAP chưa vẽ
    IF find( val = ls_string-text sub = `${image:` ) >= 0 OR find( val = ls_string-text pcre = c_tag_barcode ) >= 0.
      ev_cell = text_cell( iv_reference = lv_new_ref iv_style = lv_style iv_text = `` ).
      " >>> BEGIN KietNT21/30.11.2026/Add - ${image:trường}: ghi nhận ảnh, add_images vẽ sau
      " Giá trị lấy từ data của sheet; trống -> không vẽ
      FIND FIRST OCCURRENCE OF PCRE c_tag_image IN ls_string-text SUBMATCHES DATA(lv_image_field).
      IF sy-subrc = 0.
        DATA(lv_image) = value_text( component_ref( ir_data       = is_context-header
                                                    iv_camel_name = lv_image_field ) ).
        IF lv_image IS NOT INITIAL.
          APPEND VALUE #( column = lv_column row = iv_new_row value = lv_image ) TO ct_images.
        ENDIF.
      ENDIF.
      " <<< END KietNT21/30.11.2026/Add
      RETURN.
    ENDIF.

    " ${rowType:X} chỉ đánh dấu dòng mẫu: bỏ khỏi chữ
    DATA(lv_template) = remove_row_type( ls_string-text ).

    " Tag bảng đứng một mình: giữ kiểu dữ liệu của trường
    IF is_context-line IS BOUND AND ls_string-rich IS INITIAL.
      FIND FIRST OCCURRENCE OF PCRE c_tag_table_only IN lv_template
        SUBMATCHES DATA(lv_field) DATA(lv_merge).
      IF sy-subrc = 0.
        DATA(lr_value) = component_ref( ir_data = is_context-line iv_camel_name = lv_field ).
        ev_cell = typed_cell( EXPORTING iv_reference = lv_new_ref
                                        iv_style     = lv_style
                                        ir_value     = lr_value
                              CHANGING  cs_styles    = cs_styles ). " KietNT21/29.12.2026/Add
        IF lv_merge IS NOT INITIAL.
          APPEND VALUE #( column = lv_column row = iv_new_row value = value_text( lr_value ) ) TO ct_merge_values.
        ENDIF.
        RETURN.
      ENDIF.
    ENDIF.

    IF ls_string-rich IS NOT INITIAL.
      ev_cell = |<c r="{ lv_new_ref }"| &&
                COND string( WHEN lv_style IS NOT INITIAL THEN | s="{ lv_style }"| ) &&
                | t="inlineStr"><is>{ substitute_rich( iv_rich = ls_string-rich is_context = is_context ) }</is></c>|.
      RETURN.
    ENDIF.

    IF find( val = lv_template sub = `${table:` ) >= 0.
      " Tag bảng lẫn chữ: luôn là ô chữ
      DATA(lv_value) = substitute( iv_template = lv_template is_context = is_context ).
      ev_cell = text_cell( iv_reference = lv_new_ref iv_style = lv_style iv_text = lv_value ).
      IF find( val = lv_template sub = `|merge}` ) >= 0.
        APPEND VALUE #( column = lv_column row = iv_new_row value = lv_value ) TO ct_merge_values.
      ENDIF.
      RETURN.
    ENDIF.

    " >>> BEGIN KietNT21/29.12.2026/Add - tag của sheet đứng một mình, trường ngày -> ngày Excel
    FIND FIRST OCCURRENCE OF PCRE c_tag_header_only IN lv_template SUBMATCHES lv_field.
    IF sy-subrc = 0.
      lr_value = component_ref( ir_data = is_context-header iv_camel_name = lv_field ).
      IF is_date_value( lr_value ) = abap_true.
        ev_cell = typed_cell( EXPORTING iv_reference = lv_new_ref
                                        iv_style     = lv_style
                                        ir_value     = lr_value
                              CHANGING  cs_styles    = cs_styles ).
        RETURN.
      ENDIF.
    ENDIF.
    " <<< END KietNT21/29.12.2026/Add

    " Tag của sheet: kết quả trông như số -> ô số
    lv_value = substitute( iv_template = trim( lv_template ) is_context = is_context ).
    IF lv_value IS NOT INITIAL AND is_number( lv_value ) = abap_true.
      ev_cell = number_cell( iv_reference = lv_new_ref iv_style = lv_style iv_number = lv_value ).
    ELSE.
      ev_cell = text_cell( iv_reference = lv_new_ref iv_style = lv_style iv_text = lv_value ).
    ENDIF.
  ENDMETHOD.


  METHOD copy_sheet_parts.
    DATA lv_new TYPE string.

    CLEAR: ev_rels, ev_error.
    IF is_template-rels IS INITIAL.
      RETURN.
    ENDIF.
    ev_rels = is_template-rels.

    FIND ALL OCCURRENCES OF PCRE `<Relationship\b[^>]*/>` IN is_template-rels RESULTS DATA(lt_matches).
    LOOP AT lt_matches INTO DATA(ls_match).
      DATA(lv_counter) = sy-tabix.
      DATA(lv_element) = substring( val = is_template-rels off = ls_match-offset len = ls_match-length ).
      " Link ra ngoài (hyperlink): giữ nguyên
      IF get_attribute( iv_element = lv_element iv_name = `TargetMode` ) = `External`.
        CONTINUE.
      ENDIF.

      DATA(lv_target) = get_attribute( iv_element = lv_element iv_name = `Target` ).
      DATA(lv_source) = resolve_path( iv_base_part = is_template-path iv_target = lv_target ).
      DATA(lv_kind)   = last_segment( iv_text      = get_attribute( iv_element = lv_element iv_name = `Type` )
                                      iv_separator = `/` ).
      CASE lv_kind.
        WHEN `printerSettings`.
          lv_new = |xl/printerSettings/exlib_s{ iv_index }_{ lv_counter }.| &&
                   last_segment( iv_text = lv_source iv_separator = `.` ).
          copy_part( io_zip = io_zip iv_source = lv_source iv_target = lv_new ).
        WHEN `drawing`.
          lv_new = |xl/drawings/exlib_s{ iv_index }_{ lv_counter }.xml|.
          copy_drawing( EXPORTING io_zip      = io_zip
                                  is_template = is_template
                                  iv_source   = lv_source
                                  iv_target   = lv_new
                                  is_block    = is_block
                        IMPORTING ev_error    = ev_error ).
          IF ev_error IS NOT INITIAL.
            RETURN.
          ENDIF.
        WHEN OTHERS.
          ev_error = |sheet mẫu "{ is_template-name }" có đối tượng { lv_kind } chưa hỗ trợ dựng trong ABAP|.
          RETURN.
      ENDCASE.

      cv_types = add_override( iv_types        = cv_types
                               iv_part         = lv_new
                               iv_content_type = content_type_of( iv_types = cv_types iv_part = lv_source ) ).
      " Phần mới cùng cấp thư mục với phần cũ: Target tương đối từ xl/worksheets/
      ev_rels = replace( val  = ev_rels
                         sub  = lv_element
                         with = replace( val  = lv_element
                                         sub  = | Target="{ lv_target }"|
                                         with = | Target="../{ substring( val = lv_new off = 3 ) }"| ) ).
    ENDLOOP.
  ENDMETHOD.


  METHOD copy_drawing.
    CLEAR ev_error.

    DATA(lv_xml)  = read_part( io_zip = io_zip iv_name = iv_source ).
    DATA(lv_rels) = read_part( io_zip = io_zip iv_name = rels_path_of( iv_source ) ).

    " Chỉ ảnh tĩnh (và link ra ngoài); biểu đồ / SmartArt dùng dữ liệu sheet mẫu -> chưa hỗ trợ
    FIND ALL OCCURRENCES OF PCRE `<Relationship\b[^>]*/>` IN lv_rels RESULTS DATA(lt_matches).
    LOOP AT lt_matches INTO DATA(ls_match).
      DATA(lv_element) = substring( val = lv_rels off = ls_match-offset len = ls_match-length ).
      DATA(lv_kind)    = last_segment( iv_text      = get_attribute( iv_element = lv_element iv_name = `Type` )
                                       iv_separator = `/` ).
      IF get_attribute( iv_element = lv_element iv_name = `TargetMode` ) <> `External` AND lv_kind <> `image`.
        ev_error = |sheet mẫu "{ is_template-name }" có hình vẽ chứa { lv_kind } chưa hỗ trợ dựng trong ABAP|.
        RETURN.
      ENDIF.
    ENDLOOP.

    write_part( io_zip = io_zip iv_name = iv_target iv_text = shift_anchors( iv_xml = lv_xml is_block = is_block ) ).
    " Ảnh ../media/... cùng thư mục xl/drawings -> dùng chung ảnh của template
    IF lv_rels IS NOT INITIAL.
      write_part( io_zip = io_zip iv_name = rels_path_of( iv_target ) iv_text = lv_rels ).
    ENDIF.
  ENDMETHOD.


  METHOD delete_template.
    " Sheet mẫu và phần riêng của nó; ảnh trong xl/media giữ lại vì bản chép dùng chung
    FIND ALL OCCURRENCES OF PCRE `<Relationship\b[^>]*/>` IN is_template-rels RESULTS DATA(lt_matches).
    LOOP AT lt_matches INTO DATA(ls_match).
      DATA(lv_element) = substring( val = is_template-rels off = ls_match-offset len = ls_match-length ).
      IF get_attribute( iv_element = lv_element iv_name = `TargetMode` ) = `External` OR
         last_segment( iv_text = get_attribute( iv_element = lv_element iv_name = `Type` )
                       iv_separator = `/` ) = `image`.
        CONTINUE.
      ENDIF.
      DATA(lv_part) = resolve_path( iv_base_part = is_template-path
                                    iv_target    = get_attribute( iv_element = lv_element iv_name = `Target` ) ).
      delete_part( io_zip = io_zip iv_name = lv_part ).
      delete_part( io_zip = io_zip iv_name = rels_path_of( lv_part ) ).
      cv_types = remove_override( iv_types = cv_types iv_part = lv_part ).
    ENDLOOP.

    IF is_template-path IS NOT INITIAL.
      delete_part( io_zip = io_zip iv_name = is_template-path ).
      delete_part( io_zip = io_zip iv_name = is_template-rels_path ).
      cv_types = remove_override( iv_types = cv_types iv_part = is_template-path ).
    ENDIF.
  ENDMETHOD.


  METHOD local_names.
    DATA(lv_names) = match( val = iv_workbook pcre = `(?s)<definedNames>.*?</definedNames>` occ = 1 ).
    FIND ALL OCCURRENCES OF PCRE `(?s)<definedName\b[^>]*>.*?</definedName>` IN lv_names RESULTS DATA(lt_matches).

    LOOP AT lt_matches INTO DATA(ls_match).
      DATA(lv_element) = substring( val = lv_names off = ls_match-offset len = ls_match-length ).
      IF get_attribute( iv_element = lv_element iv_name = `localSheetId` ) <> |{ is_template-position }|.
        CONTINUE.
      ENDIF.
      DATA(lv_start)   = match( val = lv_element pcre = `^<definedName\b[^>]*>` occ = 1 ).
      DATA(lv_formula) = unescape_xml( substring( val = lv_element
                                                  off = strlen( lv_start )
                                                  len = strlen( lv_element ) - strlen( lv_start ) - 14 ) ).
      rv_names = rv_names &&
                 replace( val  = lv_start
                          pcre = `\slocalSheetId="\d+"`
                          with = | localSheetId="{ iv_position }"| ) &&
                 xml_text( rename_sheet_refs( iv_formula = lv_formula
                                              iv_old     = is_template-name
                                              iv_new     = iv_name
                                              is_block   = is_block ) ) &&
                 `</definedName>`.
    ENDLOOP.
  ENDMETHOD.


  METHOD rename_sheet_refs.
    " 'Tên sheet'!$A$1:$O$20 hoặc TenSheet!$A$1 của sheet mẫu -> sheet mới; dòng dời theo bảng
    DATA(lv_new_prefix) = |'{ replace( val = iv_new sub = `'` with = `''` occ = 0 ) }'!|.
    DATA(lv_rest)       = iv_formula.

    WHILE lv_rest IS NOT INITIAL.
      FIND FIRST OCCURRENCE OF PCRE c_sheet_ref IN lv_rest
        MATCH OFFSET DATA(lv_offset) MATCH LENGTH DATA(lv_length)
        SUBMATCHES DATA(lv_sheet) DATA(lv_range).
      IF sy-subrc <> 0.
        rv_formula = rv_formula && lv_rest.
        RETURN.
      ENDIF.

      DATA(lv_sheet_name) = lv_sheet.
      IF strlen( lv_sheet ) >= 2 AND substring( val = lv_sheet len = 1 ) = `'`.
        lv_sheet_name = replace( val = substring( val = lv_sheet off = 1 len = strlen( lv_sheet ) - 2 )
                                 sub = `''` with = `'` occ = 0 ).
      ENDIF.

      rv_formula = rv_formula && substring( val = lv_rest len = lv_offset ).
      IF to_upper( lv_sheet_name ) = to_upper( iv_old ).
        rv_formula = rv_formula && lv_new_prefix && shift_range( iv_range = lv_range is_block = is_block ).
      ELSE.
        rv_formula = rv_formula && substring( val = lv_rest off = lv_offset len = lv_length ).
      ENDIF.
      lv_rest = substring( val = lv_rest off = lv_offset + lv_length ).
    ENDWHILE.
  ENDMETHOD.


  METHOD cell_string.
    DATA(lv_type) = get_attribute( iv_element = iv_cell iv_name = `t` ).
    IF lv_type = `s`.
      FIND FIRST OCCURRENCE OF PCRE `<v>(\d+)</v>` IN iv_cell SUBMATCHES DATA(lv_index).
      IF sy-subrc = 0.
        rs_string = VALUE #( it_strings[ CONV i( lv_index ) + 1 ] OPTIONAL ).
      ENDIF.
    ELSEIF lv_type = `inlineStr`.
      FIND FIRST OCCURRENCE OF PCRE `(?s)<is>(.*)</is>` IN iv_cell SUBMATCHES DATA(lv_inner).
      IF sy-subrc = 0.
        rs_string = parse_string( lv_inner ).
      ENDIF.
    ENDIF.
  ENDMETHOD.


  METHOD parse_shared_strings.
    " Mỗi si một chuỗi, giữ đúng chỉ số
    FIND ALL OCCURRENCES OF PCRE `(?s)<si>(.*?)</si>|<si\s*/>` IN iv_xml RESULTS DATA(lt_items).
    LOOP AT lt_items INTO DATA(ls_item).
      DATA(lv_inner) = ``.
      IF lines( ls_item-submatches ) > 0 AND ls_item-submatches[ 1 ]-offset >= 0
         AND ls_item-submatches[ 1 ]-length > 0.
        lv_inner = substring( val = iv_xml
                              off = ls_item-submatches[ 1 ]-offset
                              len = ls_item-submatches[ 1 ]-length ).
      ENDIF.
      APPEND parse_string( lv_inner ) TO rt_strings.
    ENDLOOP.
  ENDMETHOD.


  METHOD parse_string.
    " Bỏ phiên âm (rPh / phoneticPr): không phải chữ hiển thị
    DATA(lv_inner) = replace( val  = iv_inner
                              pcre = `(?s)<rPh\b.*?</rPh>|<phoneticPr\b[^>]*/>`
                              with = ``
                              occ  = 0 ).
    " Chữ nhiều đoạn (r/t) được nối lại
    FIND ALL OCCURRENCES OF PCRE `(?s)<t\b[^>]*/>|<t\b[^>]*>(.*?)</t>` IN lv_inner RESULTS DATA(lt_texts).
    LOOP AT lt_texts INTO DATA(ls_text).
      IF lines( ls_text-submatches ) > 0 AND ls_text-submatches[ 1 ]-offset >= 0
         AND ls_text-submatches[ 1 ]-length > 0.
        rs_string-text = rs_string-text && substring( val = lv_inner
                                                      off = ls_text-submatches[ 1 ]-offset
                                                      len = ls_text-submatches[ 1 ]-length ).
      ENDIF.
    ENDLOOP.
    rs_string-text = unescape_xml( rs_string-text ).
    IF find( val = lv_inner pcre = `<r[\s>]` ) >= 0.
      rs_string-rich = lv_inner.
    ENDIF.
  ENDMETHOD.


  METHOD substitute.
    DATA(lv_rest) = iv_template.
    WHILE lv_rest IS NOT INITIAL.
      FIND FIRST OCCURRENCE OF PCRE c_tag_any IN lv_rest
        MATCH OFFSET DATA(lv_offset) MATCH LENGTH DATA(lv_length) SUBMATCHES DATA(lv_field) DATA(lv_name).
      IF sy-subrc <> 0.
        rv_text = rv_text && lv_rest.
        RETURN.
      ENDIF.
      rv_text = rv_text && substring( val = lv_rest len = lv_offset ) &&
                COND string( WHEN lv_field IS NOT INITIAL
                             THEN value_text( component_ref( ir_data = is_context-line iv_camel_name = lv_field ) )
                             ELSE value_text( component_ref( ir_data = is_context-header iv_camel_name = lv_name ) ) ).
      lv_rest = substring( val = lv_rest off = lv_offset + lv_length ).
    ENDWHILE.
  ENDMETHOD.


  METHOD substitute_rich.
    DATA(lv_rest) = iv_rich.
    WHILE lv_rest IS NOT INITIAL.
      FIND FIRST OCCURRENCE OF PCRE `(?s)<t\b[^>]*/>|<t\b[^>]*>(.*?)</t>` IN lv_rest
        MATCH OFFSET DATA(lv_offset) MATCH LENGTH DATA(lv_length) SUBMATCHES DATA(lv_content).
      IF sy-subrc <> 0.
        rv_rich = rv_rich && lv_rest.
        RETURN.
      ENDIF.
      DATA(lv_text) = substitute( iv_template = remove_row_type( unescape_xml( lv_content ) )
                                  is_context  = is_context ).
      rv_rich = rv_rich && substring( val = lv_rest len = lv_offset ) &&
                `<t xml:space="preserve">` && xml_text( lv_text ) && `</t>`.
      lv_rest = substring( val = lv_rest off = lv_offset + lv_length ).
    ENDWHILE.
  ENDMETHOD.


  METHOD component_ref.
    FIELD-SYMBOLS <ls_data>      TYPE any.
    FIELD-SYMBOLS <lv_component> TYPE any.

    IF ir_data IS NOT BOUND OR iv_camel_name IS INITIAL.
      RETURN.
    ENDIF.
    ASSIGN ir_data->* TO <ls_data>.
    DATA(lo_type) = cl_abap_typedescr=>describe_by_data( <ls_data> ).
    IF lo_type->kind <> cl_abap_typedescr=>kind_struct.
      RETURN.
    ENDIF.

    READ TABLE gt_component_names INTO DATA(ls_name)
         WITH TABLE KEY type = lo_type->absolute_name camel = iv_camel_name.
    IF sy-subrc <> 0.
      ls_name = VALUE #( type = lo_type->absolute_name camel = iv_camel_name ).
      LOOP AT CAST cl_abap_structdescr( lo_type )->get_included_view( ) INTO DATA(ls_component).
        IF camel_case( ls_component-name ) = iv_camel_name.
          ls_name-name = ls_component-name.
          EXIT.
        ENDIF.
      ENDLOOP.
      INSERT ls_name INTO TABLE gt_component_names.
    ENDIF.
    IF ls_name-name IS INITIAL.
      RETURN.
    ENDIF.

    ASSIGN COMPONENT ls_name-name OF STRUCTURE <ls_data> TO <lv_component>.
    IF sy-subrc = 0.
      rr_value = REF #( <lv_component> ).
    ENDIF.
  ENDMETHOD.


  METHOD value_text.
    FIELD-SYMBOLS <lv_value> TYPE any.

    IF ir_value IS NOT BOUND.
      RETURN.
    ENDIF.
    ASSIGN ir_value->* TO <lv_value>.
    DATA(lo_type) = cl_abap_typedescr=>describe_by_data( <lv_value> ).
    IF lo_type->kind <> cl_abap_typedescr=>kind_elem.
      RETURN.
    ENDIF.

    " Ngày YYYY-MM-DD, giờ HH:MM:SS, boolean true / false
    CASE lo_type->type_kind.
      WHEN cl_abap_typedescr=>typekind_date.
        DATA(lv_date) = CONV d( <lv_value> ).
        IF lv_date IS NOT INITIAL.
          rv_text = |{ lv_date(4) }-{ lv_date+4(2) }-{ lv_date+6(2) }|.
        ENDIF.
      WHEN cl_abap_typedescr=>typekind_time.
        DATA(lv_time) = CONV t( <lv_value> ).
        rv_text = |{ lv_time(2) }:{ lv_time+2(2) }:{ lv_time+4(2) }|.
      WHEN OTHERS.
        IF is_boolean_type( lo_type ) = abap_true.
          rv_text = COND #( WHEN <lv_value> IS INITIAL THEN `false` ELSE `true` ).
        ELSE.
          rv_text = |{ <lv_value> }|.
        ENDIF.
    ENDCASE.
  ENDMETHOD.


  METHOD typed_cell.
    FIELD-SYMBOLS <lv_value> TYPE any.

    IF ir_value IS NOT BOUND.
      rv_cell = text_cell( iv_reference = iv_reference iv_style = iv_style iv_text = `` ).
      RETURN.
    ENDIF.
    ASSIGN ir_value->* TO <lv_value>.
    DATA(lo_type) = cl_abap_typedescr=>describe_by_data( <lv_value> ).

    IF lo_type->kind = cl_abap_typedescr=>kind_elem AND is_numeric_type( lo_type ) = abap_true.
      rv_cell = number_cell( iv_reference = iv_reference iv_style = iv_style iv_number = |{ <lv_value> }| ).
    ELSEIF lo_type->kind = cl_abap_typedescr=>kind_elem AND is_boolean_type( lo_type ) = abap_true.
      rv_cell = |<c r="{ iv_reference }"| &&
                COND string( WHEN iv_style IS NOT INITIAL THEN | s="{ iv_style }"| ) &&
                | t="b"><v>{ COND string( WHEN <lv_value> IS INITIAL THEN `0` ELSE `1` ) }</v></c>|.
    ELSE.
      " >>> BEGIN KietNT21/29.12.2026/Add - ngày = số ngày từ mốc của workbook + style định dạng ngày
      IF is_date_value( ir_value ) = abap_true.
        DATA(lv_date) = CONV d( <lv_value> ).
        DATA(lv_days) = lv_date - cs_styles-epoch.
        " Ngày sai lịch (vd tháng 13) tính ngược không ra chính nó -> ghi chữ
        IF lv_date >= c_first_excel_date AND lv_days >= 0 AND
           CONV d( cs_styles-epoch + lv_days ) = lv_date.
          DATA(lv_date_style) = date_style( EXPORTING iv_style  = iv_style
                                            CHANGING  cs_styles = cs_styles ).
          IF lv_date_style IS NOT INITIAL.
            rv_cell = number_cell( iv_reference = iv_reference
                                   iv_style     = lv_date_style
                                   iv_number    = |{ lv_days }| ).
            RETURN.
          ENDIF.
        ENDIF.
      ENDIF.
      " <<< END KietNT21/29.12.2026/Add
      rv_cell = text_cell( iv_reference = iv_reference iv_style = iv_style iv_text = value_text( ir_value ) ).
    ENDIF.
  ENDMETHOD.


  METHOD is_date_value.
    IF ir_value IS BOUND.
      rv_is_date = xsdbool( cl_abap_typedescr=>describe_by_data_ref( ir_value )->type_kind =
                            cl_abap_typedescr=>typekind_date ).
    ENDIF.
  ENDMETHOD.


  METHOD date_style.
    " Mỗi style của template chỉ dò styles.xml một lần, kể cả khi không dựng được
    READ TABLE cs_styles-date_styles INTO DATA(ls_known) WITH KEY style = iv_style.
    IF sy-subrc = 0.
      rv_style = ls_known-date_style.
      RETURN.
    ENDIF.

    FIND FIRST OCCURRENCE OF PCRE `(?s)<cellXfs\b[^>]*>(.*?)</cellXfs>` IN cs_styles-xml
      MATCH OFFSET DATA(lv_offset) MATCH LENGTH DATA(lv_length) SUBMATCHES DATA(lv_xfs).
    IF sy-subrc = 0.
      FIND ALL OCCURRENCES OF PCRE `(?s)<xf\b[^>]*/>|<xf\b[^>]*>.*?</xf>` IN lv_xfs RESULTS DATA(lt_xfs).
      " Số style đếm từ 0
      DATA(lv_index) = CONV i( iv_style ).
      READ TABLE lt_xfs INTO DATA(ls_xf) INDEX lv_index + 1.
      IF sy-subrc = 0.
        DATA(lv_xf) = substring( val = lv_xfs off = ls_xf-offset len = ls_xf-length ).
        IF is_date_format( iv_styles    = cs_styles-xml
                           iv_format_id = get_attribute( iv_element = lv_xf iv_name = `numFmtId` ) ) = abap_true.
          rv_style = |{ lv_index }|.
        ELSE.
          lv_xf = replace( val  = lv_xf
                           pcre = `\s(?:numFmtId|applyNumberFormat)="[^"]*"`
                           with = ``
                           occ  = 0 ).
          lv_xf = replace( val  = lv_xf
                           sub  = `<xf`
                           with = |<xf numFmtId="{ c_format_short_date }" applyNumberFormat="1"| ).
          rv_style = |{ lines( lt_xfs ) }|.
          cs_styles-xml = substring( val = cs_styles-xml len = lv_offset ) &&
                          |<cellXfs count="{ lines( lt_xfs ) + 1 }">| && lv_xfs && lv_xf && `</cellXfs>` &&
                          substring( val = cs_styles-xml off = lv_offset + lv_length ).
          cs_styles-changed = abap_true.
        ENDIF.
      ENDIF.
    ENDIF.

    APPEND VALUE #( style = iv_style date_style = rv_style ) TO cs_styles-date_styles.
  ENDMETHOD.


  METHOD is_date_format.
    " Định dạng khai trong template; các mã khác là định dạng có sẵn của Excel
    DATA(lv_pattern) = `<numFmt\b[^>]*\snumFmtId="` && iv_format_id && `"[^>]*>`.
    DATA(lv_element) = match( val = iv_styles pcre = lv_pattern occ = 1 ).
    IF lv_element IS INITIAL.
      DATA(lv_id) = CONV i( iv_format_id ).
      rv_is_date = xsdbool( lv_id BETWEEN 14 AND 17 OR lv_id = 22 OR lv_id BETWEEN 27 AND 31 OR
                            lv_id = 36 OR lv_id BETWEEN 50 AND 58 ).
      RETURN.
    ENDIF.

    " Bỏ chữ cố định và phần trong ngoặc vuông (vd "VND", [Red]) rồi tìm ngày, năm hoặc tháng không kèm giờ
    DATA(lv_code) = replace( val  = unescape_xml( get_attribute( iv_element = lv_element iv_name = `formatCode` ) )
                             pcre = `"[^"]*"|\\.|\[[^\]]*\]|[_*].`
                             with = ``
                             occ  = 0 ).
    rv_is_date = xsdbool( find( val = lv_code pcre = `(?i)[dy]|^[^hs]*m[^hs]*$` ) >= 0 ).
  ENDMETHOD.


  METHOD text_cell.
    DATA(lv_attributes) = |r="{ iv_reference }"| &&
                          COND string( WHEN iv_style IS NOT INITIAL THEN | s="{ iv_style }"| ).
    IF iv_text IS INITIAL.
      rv_cell = |<c { lv_attributes }/>|.
    ELSE.
      rv_cell = |<c { lv_attributes } t="inlineStr"><is><t xml:space="preserve">{ xml_text( iv_text ) }</t></is></c>|.
    ENDIF.
  ENDMETHOD.


  METHOD number_cell.
    rv_cell = |<c r="{ iv_reference }"| &&
              COND string( WHEN iv_style IS NOT INITIAL THEN | s="{ iv_style }"| ) &&
              |><v>{ normalize_number( iv_number ) }</v></c>|.
  ENDMETHOD.


  METHOD unshare_formula.
    rv_cell = iv_cell.
    DATA(lv_formula) = match( val = iv_cell pcre = `(?s)<f\b[^>]*/>|<f\b[^>]*>.*?</f>` occ = 1 ).
    IF lv_formula IS INITIAL OR find( val = lv_formula pcre = `\s(?:t="(?:shared|array)"|ref=|si=)` ) < 0.
      RETURN.
    ENDIF.

    IF matches( val = lv_formula pcre = `<f\b[^>]*/>` ).
      " Ô phụ thuộc của shared formula: không còn ô gốc -> chỉ giữ giá trị
      rv_cell = replace( val = rv_cell sub = lv_formula with = `` ).
    ELSE.
      DATA(lv_start) = match( val = lv_formula pcre = `^<f\b[^>]*>` occ = 1 ).
      rv_cell = replace( val  = rv_cell
                         sub  = lv_start
                         with = replace( val  = lv_start
                                         pcre = `\s(?:t="(?:shared|array)"|ref="[^"]*"|si="\d+")`
                                         with = ``
                                         occ  = 0 ) ).
    ENDIF.
  ENDMETHOD.


  METHOD item_level.
    " Loại dòng nằm ở component ROW_TYPE
    rv_level = to_upper( value_text( component_ref( ir_data = ir_item iv_camel_name = `rowType` ) ) ).
    IF rv_level IS INITIAL.
      rv_level = c_level_default.
    ENDIF.
  ENDMETHOD.


  METHOD is_number.
    " Chuỗi số -> ô số; mã có số 0 đầu (02) giữ chữ.
    " Quá 15 chữ số giữ chữ (Excel chỉ giữ 15 chữ số, mã dài sẽ bị làm tròn)
    rv_is_number = xsdbool( matches( val = iv_text pcre = `[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?` )
                            AND NOT matches( val = iv_text pcre = `0\d.*` )
                            AND count( val = iv_text pcre = `\d` ) <= 15 ).
  ENDMETHOD.


  METHOD normalize_number.
    " Dạng số hợp lệ cho thẻ v: bỏ dấu +, '.5' -> '0.5', '12.' -> '12.0'
    rv_text = replace( val = iv_text pcre = `^\+` with = `` ).
    IF matches( val = rv_text pcre = `-?\..*` ).
      rv_text = replace( val = rv_text sub = `.` with = `0.` ).
    ENDIF.
    rv_text = replace( val = rv_text pcre = `\.(?=[eE]|$)` with = `.0` ).
  ENDMETHOD.


  METHOD is_numeric_type.
    rv_is_numeric = xsdbool( io_type->type_kind = cl_abap_typedescr=>typekind_int OR
                             io_type->type_kind = cl_abap_typedescr=>typekind_int1 OR
                             io_type->type_kind = cl_abap_typedescr=>typekind_int2 OR
                             io_type->type_kind = cl_abap_typedescr=>typekind_int8 OR
                             io_type->type_kind = cl_abap_typedescr=>typekind_packed OR
                             io_type->type_kind = cl_abap_typedescr=>typekind_decfloat16 OR
                             io_type->type_kind = cl_abap_typedescr=>typekind_decfloat34 OR
                             io_type->type_kind = cl_abap_typedescr=>typekind_float ).
  ENDMETHOD.


  METHOD is_boolean_type.
    " Các kiểu coi là boolean (true / false)
    DATA(lv_name) = io_type->get_relative_name( ).
    rv_is_boolean = xsdbool( io_type->type_kind = cl_abap_typedescr=>typekind_char AND
                             ( lv_name = `ABAP_BOOL` OR lv_name = `ABAP_BOOLEAN` OR lv_name = `XSDBOOLEAN` OR
                               lv_name = `BOOLEAN` OR lv_name = `BOOLE_D` OR lv_name = `XFELD` ) ).
  ENDMETHOD.


  METHOD camel_case.
    SPLIT to_lower( iv_name ) AT `_` INTO TABLE DATA(lt_parts).
    LOOP AT lt_parts INTO DATA(lv_part) WHERE table_line IS NOT INITIAL.
      rv_name = rv_name && COND string( WHEN rv_name IS INITIAL
                                        THEN lv_part
                                        ELSE to_upper( substring( val = lv_part len = 1 ) ) &&
                                             substring( val = lv_part off = 1 ) ).
    ENDLOOP.
  ENDMETHOD.


  METHOD shift_row.
    rv_row = COND #( WHEN is_block-first > 0 AND iv_row > is_block-last
                     THEN iv_row + is_block-delta
                     ELSE iv_row ).
  ENDMETHOD.


  METHOD shift_rows.
    IF is_block-first = 0 OR is_block-delta = 0 OR cv_max < is_block-first.
      RETURN.
    ENDIF.
    IF cv_min > is_block-last.
      cv_min = cv_min + is_block-delta.
      cv_max = cv_max + is_block-delta.
    ELSE.
      cv_max = nmax( val1 = cv_max + is_block-delta val2 = cv_min ).
    ENDIF.
  ENDMETHOD.


  METHOD shift_range.
    DATA lv_min TYPE i.
    DATA lv_max TYPE i.

    rv_range = iv_range.

    " Ô / vùng ô, có thể có $
    FIND FIRST OCCURRENCE OF PCRE `^(\$?[A-Z]{1,3}\$?)(\d+)(?::(\$?[A-Z]{1,3}\$?)(\d+))?$` IN iv_range
      SUBMATCHES DATA(lv_col1) DATA(lv_row1) DATA(lv_col2) DATA(lv_row2).
    IF sy-subrc = 0.
      lv_min = lv_row1.
      lv_max = COND #( WHEN lv_col2 IS INITIAL THEN lv_min ELSE CONV i( lv_row2 ) ).
      shift_rows( EXPORTING is_block = is_block
                  CHANGING  cv_min   = lv_min
                            cv_max   = lv_max ).
      rv_range = COND #( WHEN lv_col2 IS INITIAL AND lv_min = lv_max
                         THEN |{ lv_col1 }{ lv_min }|
                         WHEN lv_col2 IS INITIAL
                         THEN |{ lv_col1 }{ lv_min }:{ lv_col1 }{ lv_max }|
                         ELSE |{ lv_col1 }{ lv_min }:{ lv_col2 }{ lv_max }| ).
      RETURN.
    ENDIF.

    " Cả dòng ($9:$9, dòng lặp khi in)
    FIND FIRST OCCURRENCE OF PCRE `^(\$?)(\d+):(\$?)(\d+)$` IN iv_range
      SUBMATCHES DATA(lv_dollar1) DATA(lv_number1) DATA(lv_dollar2) DATA(lv_number2).
    IF sy-subrc = 0.
      lv_min = lv_number1.
      lv_max = lv_number2.
      shift_rows( EXPORTING is_block = is_block
                  CHANGING  cv_min   = lv_min
                            cv_max   = lv_max ).
      rv_range = |{ lv_dollar1 }{ lv_min }:{ lv_dollar2 }{ lv_max }|.
    ENDIF.
  ENDMETHOD.


  METHOD shift_sqref.
    SPLIT iv_sqref AT ` ` INTO TABLE DATA(lt_ranges).
    rv_sqref = concat_lines_of( table = VALUE string_table( FOR lv_range IN lt_ranges
                                                            WHERE ( table_line IS NOT INITIAL )
                                                            ( shift_range( iv_range = lv_range
                                                                           is_block = is_block ) ) )
                                sep   = ` ` ).
  ENDMETHOD.


  METHOD shift_attributes.
    rv_xml = iv_xml.
    FIND ALL OCCURRENCES OF PCRE iv_pattern IN iv_xml RESULTS DATA(lt_matches).
    " Thay từ cuối lên: vị trí các thẻ phía trước không đổi
    SORT lt_matches BY offset DESCENDING.
    LOOP AT lt_matches INTO DATA(ls_match).
      DATA(lv_element) = substring( val = rv_xml off = ls_match-offset len = ls_match-length ).
      DATA(lv_value)   = get_attribute( iv_element = lv_element iv_name = iv_attribute ).
      IF lv_value IS INITIAL.
        CONTINUE.
      ENDIF.
      rv_xml = substring( val = rv_xml len = ls_match-offset ) &&
               replace( val  = lv_element
                        sub  = | { iv_attribute }="{ lv_value }"|
                        with = | { iv_attribute }="{ shift_sqref( iv_sqref = lv_value is_block = is_block ) }"| ) &&
               substring( val = rv_xml off = ls_match-offset + ls_match-length ).
    ENDLOOP.
  ENDMETHOD.


  METHOD shift_anchors.
    rv_xml = iv_xml.
    IF is_block-first = 0 OR is_block-delta = 0.
      RETURN.
    ENDIF.
    FIND ALL OCCURRENCES OF PCRE `<(\w+:)?row>(\d+)</(\w+:)?row>` IN iv_xml RESULTS DATA(lt_matches).
    SORT lt_matches BY offset DESCENDING.
    LOOP AT lt_matches INTO DATA(ls_match).
      DATA(ls_number) = ls_match-submatches[ 2 ].
      " Dòng trong hình vẽ tính từ 0
      DATA(lv_row) = CONV i( substring( val = iv_xml off = ls_number-offset len = ls_number-length ) ) + 1.
      IF lv_row > is_block-last.
        rv_xml = substring( val = rv_xml len = ls_number-offset ) &&
                 |{ lv_row + is_block-delta - 1 }| &&
                 substring( val = rv_xml off = ls_number-offset + ls_number-length ).
      ENDIF.
    ENDLOOP.
  ENDMETHOD.


  METHOD split_range.
    CLEAR: ev_col1, ev_row1, ev_col2, ev_row2.
    FIND FIRST OCCURRENCE OF PCRE `^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$` IN iv_range
      SUBMATCHES ev_col1 DATA(lv_row1) ev_col2 DATA(lv_row2).
    IF sy-subrc <> 0.
      CLEAR ev_col1.
      RETURN.
    ENDIF.
    ev_row1 = lv_row1.
    IF ev_col2 IS INITIAL.
      ev_col2 = ev_col1.
      ev_row2 = ev_row1.
    ELSE.
      ev_row2 = lv_row2.
    ENDIF.
  ENDMETHOD.


  METHOD insert_before.
    DATA(lv_position) = -1.
    LOOP AT it_followers INTO DATA(lv_follower).
      DATA(lv_found) = find( val = iv_xml sub = lv_follower ).
      IF lv_found >= 0 AND ( lv_position < 0 OR lv_found < lv_position ).
        lv_position = lv_found.
      ENDIF.
    ENDLOOP.
    IF lv_position < 0.
      rv_xml = iv_xml.
      RETURN.
    ENDIF.
    rv_xml = substring( val = iv_xml len = lv_position ) && iv_insert && substring( val = iv_xml off = lv_position ).
  ENDMETHOD.


  METHOD content_type_of.
    FIND ALL OCCURRENCES OF PCRE `<Override\b[^>]*/>` IN iv_types RESULTS DATA(lt_overrides).
    LOOP AT lt_overrides INTO DATA(ls_override).
      DATA(lv_override) = substring( val = iv_types off = ls_override-offset len = ls_override-length ).
      IF get_attribute( iv_element = lv_override iv_name = `PartName` ) = `/` && iv_part.
        rv_type = get_attribute( iv_element = lv_override iv_name = `ContentType` ).
        RETURN.
      ENDIF.
    ENDLOOP.

    DATA(lv_extension) = to_lower( last_segment( iv_text = iv_part iv_separator = `.` ) ).
    FIND ALL OCCURRENCES OF PCRE `<Default\b[^>]*/>` IN iv_types RESULTS DATA(lt_defaults).
    LOOP AT lt_defaults INTO DATA(ls_default).
      DATA(lv_default) = substring( val = iv_types off = ls_default-offset len = ls_default-length ).
      IF to_lower( get_attribute( iv_element = lv_default iv_name = `Extension` ) ) = lv_extension.
        rv_type = get_attribute( iv_element = lv_default iv_name = `ContentType` ).
        RETURN.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.


  METHOD add_override.
    rv_types = iv_types.
    IF iv_content_type IS INITIAL.
      RETURN.
    ENDIF.
    rv_types = replace( val  = rv_types
                        sub  = `</Types>`
                        with = |<Override PartName="/{ iv_part }" ContentType="{ iv_content_type }"/></Types>| ).
  ENDMETHOD.


  METHOD remove_override.
    rv_types = iv_types.
    FIND ALL OCCURRENCES OF PCRE `<Override\b[^>]*/>` IN iv_types RESULTS DATA(lt_overrides).
    LOOP AT lt_overrides INTO DATA(ls_override).
      DATA(lv_override) = substring( val = iv_types off = ls_override-offset len = ls_override-length ).
      IF get_attribute( iv_element = lv_override iv_name = `PartName` ) = `/` && iv_part.
        rv_types = replace( val = rv_types sub = lv_override with = `` ).
        RETURN.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.


  METHOD get_attribute.
    DATA(lv_start)   = match( val = iv_element pcre = `^<[^>]*>` occ = 1 ).
    DATA(lv_pattern) = `\s` && iv_name && `="([^"]*)"`.
    FIND FIRST OCCURRENCE OF PCRE lv_pattern IN lv_start SUBMATCHES rv_value.
  ENDMETHOD.


  METHOD resolve_path.
    DATA lt_path TYPE string_table.

    IF iv_target IS INITIAL.
      RETURN.
    ENDIF.
    IF substring( val = iv_target len = 1 ) = `/`.
      rv_path = substring( val = iv_target off = 1 ).
      RETURN.
    ENDIF.

    " Thư mục của phần gốc, rồi đi theo Target (.. = lên một cấp)
    SPLIT iv_base_part AT `/` INTO TABLE lt_path.
    DELETE lt_path INDEX lines( lt_path ).
    SPLIT iv_target AT `/` INTO TABLE DATA(lt_target).
    LOOP AT lt_target INTO DATA(lv_segment).
      IF lv_segment = `..`.
        IF lt_path IS NOT INITIAL.
          DELETE lt_path INDEX lines( lt_path ).
        ENDIF.
      ELSEIF lv_segment IS NOT INITIAL AND lv_segment <> `.`.
        APPEND lv_segment TO lt_path.
      ENDIF.
    ENDLOOP.
    rv_path = concat_lines_of( table = lt_path sep = `/` ).
  ENDMETHOD.


  METHOD rels_path_of.
    DATA(lv_slash) = find( val = iv_part sub = `/` occ = -1 ).
    rv_path = substring( val = iv_part len = lv_slash + 1 ) && `_rels/` &&
              substring( val = iv_part off = lv_slash + 1 ) && `.rels`.
  ENDMETHOD.


  METHOD last_segment.
    DATA(lv_position) = find( val = iv_text sub = iv_separator occ = -1 ).
    rv_segment = COND #( WHEN lv_position < 0
                         THEN iv_text
                         ELSE substring( val = iv_text off = lv_position + strlen( iv_separator ) ) ).
  ENDMETHOD.


  METHOD trim.
    rv_text = replace( val = iv_text pcre = `^\s+|\s+$` with = `` occ = 0 ).
  ENDMETHOD.


  METHOD remove_row_type.
    rv_text = replace( val = iv_text pcre = c_tag_row_type with = `` occ = 0 ).
  ENDMETHOD.


  METHOD xml_text.
    rv_text = escape( val    = replace( val  = iv_text
                                        pcre = `[\x{00}-\x{08}\x{0B}\x{0C}\x{0E}-\x{1F}]`
                                        with = ``
                                        occ  = 0 )
                      format = cl_abap_format=>e_xml_text ).
  ENDMETHOD.


  METHOD unescape_xml.
    rv_text = replace( val = iv_text  sub = `&lt;`   with = `<` occ = 0 ).
    rv_text = replace( val = rv_text  sub = `&gt;`   with = `>` occ = 0 ).
    rv_text = replace( val = rv_text  sub = `&quot;` with = `"` occ = 0 ).
    rv_text = replace( val = rv_text  sub = `&apos;` with = `'` occ = 0 ).
    rv_text = replace( val = rv_text  sub = `&amp;`  with = `&` occ = 0 ).
  ENDMETHOD.


  METHOD read_part.
    io_zip->get( EXPORTING  name    = iv_name
                 IMPORTING  content = DATA(lv_content)
                 EXCEPTIONS OTHERS  = 1 ).
    IF sy-subrc = 0 AND lv_content IS NOT INITIAL.
      rv_text = cl_abap_conv_codepage=>create_in( codepage = `UTF-8` )->convert( lv_content ).
    ENDIF.
  ENDMETHOD.


  METHOD write_part.
    delete_part( io_zip = io_zip iv_name = iv_name ).
    io_zip->add( name    = iv_name
                 content = cl_abap_conv_codepage=>create_out( codepage = `UTF-8` )->convert( iv_text ) ).
  ENDMETHOD.


  METHOD copy_part.
    io_zip->get( EXPORTING  name    = iv_source
                 IMPORTING  content = DATA(lv_content)
                 EXCEPTIONS OTHERS  = 1 ).
    IF sy-subrc = 0.
      delete_part( io_zip = io_zip iv_name = iv_target ).
      io_zip->add( name = iv_target content = lv_content ).
    ENDIF.
  ENDMETHOD.


  METHOD delete_part.
    " Phần không có trong gói (sy-subrc <> 0): không có gì để xóa
    io_zip->delete( EXPORTING  name   = iv_name
                    EXCEPTIONS OTHERS = 1 ).
  ENDMETHOD.


  METHOD set_image_anchors.
    " KietNT21/30.11.2026/Add - ảnh ${image:..}
    DATA lt_areas TYPE tt_merge_areas.

    " Vùng merge theo ô đầu, sắp xếp để tìm nhị phân
    LOOP AT it_merges INTO DATA(lv_merge).
      split_range( EXPORTING iv_range = lv_merge
                   IMPORTING ev_col1  = DATA(lv_col1)
                             ev_row1  = DATA(lv_row1)
                             ev_col2  = DATA(lv_col2)
                             ev_row2  = DATA(lv_row2) ).
      IF lv_col1 IS NOT INITIAL.
        APPEND VALUE #( start = |{ lv_col1 }{ lv_row1 }| col2 = lv_col2 row2 = lv_row2 ) TO lt_areas.
      ENDIF.
    ENDLOOP.
    SORT lt_areas BY start.

    " from = ô chứa tag (tính từ 0), to = hết ô đó hoặc hết ô cuối vùng merge bắt đầu ở ô đó
    LOOP AT ct_images ASSIGNING FIELD-SYMBOL(<ls_image>).
      <ls_image>-from_col = column_index( <ls_image>-column ).
      <ls_image>-from_row = <ls_image>-row - 1.
      <ls_image>-to_col   = <ls_image>-from_col + 1.
      <ls_image>-to_row   = <ls_image>-row.

      DATA(lv_start) = |{ <ls_image>-column }{ <ls_image>-row }|.
      READ TABLE lt_areas INTO DATA(ls_area) WITH KEY start = lv_start BINARY SEARCH.
      IF sy-subrc = 0.
        <ls_image>-to_col = column_index( ls_area-col2 ) + 1.
        <ls_image>-to_row = ls_area-row2.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.


  METHOD add_images.
    " KietNT21/30.11.2026/Add
    DATA lv_anchors     TYPE string.
    DATA lv_image_rels  TYPE string.
    DATA lv_number      TYPE i.
    DATA lv_media       TYPE string.

    " 1. Tệp ảnh + ảnh trong hình vẽ; giá trị không giải được thì bỏ qua (ô để trống)
    LOOP AT it_images INTO DATA(ls_image).
      media_part( EXPORTING io_zip   = io_zip
                            iv_value = ls_image-value
                  IMPORTING ev_path  = lv_media
                  CHANGING  cv_types = cv_types
                            ct_media = ct_media ).
      IF lv_media IS INITIAL.
        CONTINUE.
      ENDIF.
      lv_number = lv_number + 1.
      DATA(lv_rel_id) = |rIdExLibImg{ lv_number }|.
      lv_image_rels = lv_image_rels &&
                      |<Relationship Id="{ lv_rel_id }" Type="{ c_rel_image }"| &&
                      | Target="../media/{ last_segment( iv_text = lv_media iv_separator = `/` ) }"/>|.
      " id hình trong một hình vẽ phải khác nhau: chừa chỗ cho hình có sẵn của sheet mẫu
      lv_anchors = lv_anchors && picture_anchor( is_image    = ls_image
                                                 iv_shape_id = 1000 + lv_number
                                                 iv_rel_id   = lv_rel_id ).
    ENDLOOP.
    IF lv_anchors IS INITIAL.
      RETURN.
    ENDIF.

    " 2. Hình vẽ của sheet: có sẵn (ảnh tĩnh chép từ sheet mẫu) thì nối vào, không thì tạo mới
    DATA(lv_drawing_rel)  = match( val = cv_sheet_rels pcre = `<Relationship\b[^>]*/drawing"[^>]*/>` occ = 1 ).
    DATA(lv_new_drawing)  = xsdbool( lv_drawing_rel IS INITIAL ).
    DATA(lv_drawing_part) = ``.
    DATA(lv_drawing_xml)  = ``.
    DATA(lv_drawing_rels) = ``.
    IF lv_new_drawing = abap_true.
      lv_drawing_part = |xl/drawings/exlib_img_d{ iv_index }.xml|.
    ELSE.
      lv_drawing_part = resolve_path( iv_base_part = iv_sheet_part
                                      iv_target    = get_attribute( iv_element = lv_drawing_rel
                                                                    iv_name    = `Target` ) ).
      lv_drawing_xml  = read_part( io_zip = io_zip iv_name = lv_drawing_part ).
      lv_drawing_rels = read_part( io_zip = io_zip iv_name = rels_path_of( lv_drawing_part ) ).
    ENDIF.
    IF find( val = lv_drawing_xml sub = `</` occ = -1 ) < 0.
      lv_drawing_xml = |<?xml version="1.0" encoding="UTF-8" standalone="yes"?>| &&
                       |<xdr:wsDr xmlns:xdr="{ c_ns_xdr }" xmlns:a="{ c_ns_a }"></xdr:wsDr>|.
    ENDIF.
    IF find( val = lv_drawing_rels sub = `</Relationships>` ) < 0.
      lv_drawing_rels = |<?xml version="1.0" encoding="UTF-8" standalone="yes"?>| &&
                        |<Relationships xmlns="{ c_ns_package_rels }"></Relationships>|.
    ENDIF.

    " Ảnh nối cuối hình vẽ (trước thẻ đóng xdr:wsDr), liên kết ảnh nối cuối rels của hình vẽ
    DATA(lv_close) = find( val = lv_drawing_xml sub = `</` occ = -1 ).
    lv_drawing_xml = substring( val = lv_drawing_xml len = lv_close ) && lv_anchors &&
                     substring( val = lv_drawing_xml off = lv_close ).
    lv_drawing_rels = replace( val  = lv_drawing_rels
                               sub  = `</Relationships>`
                               with = lv_image_rels && `</Relationships>` ).
    write_part( io_zip = io_zip iv_name = lv_drawing_part iv_text = lv_drawing_xml ).
    write_part( io_zip = io_zip iv_name = rels_path_of( lv_drawing_part ) iv_text = lv_drawing_rels ).

    IF lv_new_drawing = abap_false.
      RETURN.
    ENDIF.

    " 3. Hình vẽ mới: content type, liên kết sheet -> hình vẽ, thẻ drawing trong sheet
    cv_types = add_override( iv_types        = cv_types
                             iv_part         = lv_drawing_part
                             iv_content_type = c_ct_drawing ).

    IF find( val = cv_sheet_rels sub = `</Relationships>` ) < 0.
      cv_sheet_rels = |<?xml version="1.0" encoding="UTF-8" standalone="yes"?>| &&
                      |<Relationships xmlns="{ c_ns_package_rels }"></Relationships>|.
    ENDIF.
    cv_sheet_rels = replace( val  = cv_sheet_rels
                             sub  = `</Relationships>`
                             with = |<Relationship Id="{ c_drawing_rel_id }" Type="{ c_rel_drawing }"| &&
                                    | Target="../drawings/exlib_img_d{ iv_index }.xml"/></Relationships>| ).

    " r:id cần namespace r trên thẻ worksheet
    DATA(lv_root) = match( val = cv_sheet_xml pcre = `<worksheet\b[^>]*>` occ = 1 ).
    IF lv_root IS NOT INITIAL AND find( val = lv_root sub = ` xmlns:r=` ) < 0.
      cv_sheet_xml = replace( val  = cv_sheet_xml
                              sub  = lv_root
                              with = replace( val  = lv_root
                                              sub  = `<worksheet`
                                              with = |<worksheet xmlns:r="{ c_ns_relationships }"| ) ).
    ENDIF.

    " Thẻ drawing theo thứ tự phần tử của chuẩn (sau pageSetup / headerFooter...).
    " Chỉ tìm sau conditionalFormatting cuối: cfRule có thể chứa extLst lồng bên trong
    DATA(lv_from) = nmax( val1 = find( val = cv_sheet_xml sub = `</conditionalFormatting>` occ = -1 )
                          val2 = 0 ).
    cv_sheet_xml = substring( val = cv_sheet_xml len = lv_from ) &&
                   insert_before( iv_xml       = substring( val = cv_sheet_xml off = lv_from )
                                  iv_insert    = |<drawing r:id="{ c_drawing_rel_id }"/>|
                                  it_followers = VALUE #( ( `<legacyDrawing` ) ( `<drawingHF` )
                                                          ( `<picture` ) ( `<oleObjects` )
                                                          ( `<controls` ) ( `<webPublishItems` )
                                                          ( `<tableParts` ) ( `<extLst` )
                                                          ( `</worksheet>` ) ) ).
  ENDMETHOD.


  METHOD media_part.
    " KietNT21/30.11.2026/Add
    DATA lv_binary TYPE xstring.

    CLEAR ev_path.

    " Ảnh giống nhau (logo lặp ở mọi sheet): một tệp
    READ TABLE ct_media INTO DATA(ls_media) WITH KEY value = iv_value BINARY SEARCH.
    IF sy-subrc = 0.
      ev_path = ls_media-path.
      RETURN.
    ENDIF.
    " Vị trí chèn giữ thứ tự cho BINARY SEARCH (lấy ngay, các lệnh sau đổi sy-tabix)
    DATA(lv_insert_at) = sy-tabix.

    " data:image/png;base64,... hoặc Base64 thuần (coi là PNG)
    DATA(lv_mime)   = `image/png`.
    DATA(lv_base64) = iv_value.
    FIND FIRST OCCURRENCE OF PCRE `^data:([^;,]+)[^,]*,` IN iv_value
      MATCH LENGTH DATA(lv_head_length) SUBMATCHES DATA(lv_type).
    IF sy-subrc = 0.
      lv_mime   = to_lower( lv_type ).
      lv_base64 = substring( val = iv_value off = lv_head_length ).
    ENDIF.

    DATA(lv_extension) = SWITCH string( lv_mime
                                        WHEN `image/jpeg` OR `image/jpg` THEN `jpeg`
                                        WHEN `image/gif`                 THEN `gif`
                                        ELSE                                  `png` ).
    lv_mime = |image/{ lv_extension }|.

    TRY.
        lv_binary = cl_web_http_utility=>decode_x_base64( lv_base64 ).
      CATCH cx_root.
        CLEAR lv_binary.
    ENDTRY.
    IF lv_binary IS INITIAL.
      RETURN.
    ENDIF.

    ev_path = |xl/media/exlib_img{ lines( ct_media ) + 1 }.{ lv_extension }|.
    delete_part( io_zip = io_zip iv_name = ev_path ).
    io_zip->add( name = ev_path content = lv_binary ).
    IF content_type_of( iv_types = cv_types iv_part = ev_path ) IS INITIAL.
      cv_types = add_override( iv_types = cv_types iv_part = ev_path iv_content_type = lv_mime ).
    ENDIF.

    INSERT VALUE #( value = iv_value path = ev_path ) INTO ct_media INDEX lv_insert_at.
  ENDMETHOD.


  METHOD picture_anchor.
    " KietNT21/30.11.2026/Add - cùng cấu trúc ExcelJS ghi (pic + blipFill stretch + spPr xfrm 0 / rect); ảnh co giãn theo ô
    rv_xml = |<xdr:twoCellAnchor xmlns:xdr="{ c_ns_xdr }" xmlns:a="{ c_ns_a }"| &&
             | xmlns:r="{ c_ns_relationships }" editAs="twoCell">| &&
             |<xdr:from><xdr:col>{ is_image-from_col }</xdr:col><xdr:colOff>0</xdr:colOff>| &&
             |<xdr:row>{ is_image-from_row }</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>| &&
             |<xdr:to><xdr:col>{ is_image-to_col }</xdr:col><xdr:colOff>0</xdr:colOff>| &&
             |<xdr:row>{ is_image-to_row }</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>| &&
             |<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{ iv_shape_id }" name="Picture { iv_shape_id }"/>| &&
             |<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>| &&
             |<xdr:blipFill><a:blip r:embed="{ iv_rel_id }"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>| &&
             |<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>| &&
             |<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>| &&
             |<xdr:clientData/></xdr:twoCellAnchor>|.
  ENDMETHOD.


  METHOD column_index.
    " KietNT21/30.11.2026/Add
    CONSTANTS lc_letters TYPE string VALUE `ABCDEFGHIJKLMNOPQRSTUVWXYZ`.

    DATA(lv_column) = to_upper( iv_column ).
    DATA(lv_number) = 0.
    DO strlen( lv_column ) TIMES.
      lv_number = lv_number * 26 +
                  find( val = lc_letters sub = substring( val = lv_column off = sy-index - 1 len = 1 ) ) + 1.
    ENDDO.
    rv_index = lv_number - 1.
  ENDMETHOD.
ENDCLASS.
