INTERFACE zif_ex_lib_types
  PUBLIC .

  TYPES:
    " 1. Cấu trúc đại diện cho 1 Object Sheet
    BEGIN OF ty_sheet,
      sheet_name TYPE zde_ex_lib_sheetname, " Tên của Sheet
      " [MULTI-TEMPLATE] Tên sheet mẫu trong file template để clone ra sheet này.
      " OPTIONAL: để trống thì thư viện dùng sheet đầu tiên của file template,
      " đúng bằng hành vi cũ -> các App đang chạy không phải sửa gì.
      template_sheet TYPE zde_ex_lib_sheetname,
      data      TYPE REF TO data, " <-- Đây là chìa khóa "Dynamic", chứa được mọi thứ
    END OF ty_sheet,

    " 2. Cấu trúc đại diện cho Array (Mảng) các Sheets
    tt_sheets TYPE STANDARD TABLE OF ty_sheet WITH DEFAULT KEY.

ENDINTERFACE.
