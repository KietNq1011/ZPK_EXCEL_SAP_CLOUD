" Kiểm bộ dựng .xlsx với template tạo ngay trong bộ nhớ: không đọc DB
CLASS ltc_xlsx DEFINITION FINAL FOR TESTING
  DURATION SHORT
  RISK LEVEL HARMLESS.

  PRIVATE SECTION.
    TYPES:
      BEGIN OF ty_line,
        item_name TYPE string,
        qty       TYPE i,
      END OF ty_line,
      tt_lines TYPE STANDARD TABLE OF ty_line WITH EMPTY KEY,
      BEGIN OF ty_data,
        doc_title TYPE string,
        lines     TYPE tt_lines,
      END OF ty_data.

    METHODS build_template
      RETURNING VALUE(rv_template) TYPE xstring.

    METHODS add_part
      IMPORTING io_zip  TYPE REF TO cl_abap_zip
                iv_name TYPE string
                iv_xml  TYPE string.

    METHODS sheet_name_is_valid_for_excel FOR TESTING.
    METHODS header_and_lines_are_filled   FOR TESTING RAISING cx_static_check.
    METHODS result_sheet_names_are_unique FOR TESTING RAISING cx_static_check.
    METHODS unknown_template_is_reported  FOR TESTING RAISING cx_static_check.
ENDCLASS.


CLASS ltc_xlsx IMPLEMENTATION.

  METHOD build_template.
    DATA(lo_zip) = NEW cl_abap_zip( ).

    add_part( io_zip = lo_zip iv_name = `[Content_Types].xml` iv_xml =
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` &&
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` &&
      `<Default Extension="xml" ContentType="application/xml"/>` &&
      `<Override PartName="/xl/workbook.xml" ` &&
      `ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` &&
      `<Override PartName="/xl/worksheets/sheet1.xml" ` &&
      `ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` &&
      `</Types>` ).
    add_part( io_zip = lo_zip iv_name = `xl/workbook.xml` iv_xml =
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ` &&
      `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` &&
      `<sheets><sheet name="TPL" sheetId="1" r:id="rId1"/></sheets></workbook>` ).
    add_part( io_zip = lo_zip iv_name = `xl/_rels/workbook.xml.rels` iv_xml =
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` &&
      `<Relationship Id="rId1" ` &&
      `Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" ` &&
      `Target="worksheets/sheet1.xml"/></Relationships>` ).
    add_part( io_zip = lo_zip iv_name = `xl/worksheets/sheet1.xml` iv_xml =
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>` &&
      `<row r="1"><c r="A1" t="inlineStr"><is><t>${docTitle}</t></is></c></row>` &&
      `<row r="2"><c r="A2" t="inlineStr"><is><t>${table:lines.itemName}</t></is></c>` &&
      `<c r="B2" t="inlineStr"><is><t>${table:lines.qty}</t></is></c></row>` &&
      `<row r="3"><c r="A3" t="inlineStr"><is><t>Footer</t></is></c></row>` &&
      `</sheetData></worksheet>` ).

    rv_template = lo_zip->save( ).
  ENDMETHOD.

  METHOD add_part.
    io_zip->add( name    = iv_name
                 content = cl_abap_conv_codepage=>create_out( )->convert( iv_xml ) ).
  ENDMETHOD.

  METHOD sheet_name_is_valid_for_excel.
    cl_abap_unit_assert=>assert_equals( act = zcl_ex_lib_xlsx=>to_sheet_name( iv_name = `A/B:C`
                                                                              it_used = VALUE #( ) )
                                        exp = `A_B_C` ).
    cl_abap_unit_assert=>assert_equals( act = strlen( zcl_ex_lib_xlsx=>to_sheet_name(
                                                        iv_name = repeat( val = `N` occ = 40 )
                                                        it_used = VALUE #( ( repeat( val = `N` occ = 31 ) ) ) ) )
                                        exp = 31 ).
  ENDMETHOD.

  METHOD header_and_lines_are_filled.
    DATA lv_sheet TYPE xstring.

    zcl_ex_lib_xlsx=>render(
      EXPORTING iv_template = build_template( )
                it_sheets   = VALUE #( ( sheet_name     = 'Result'
                                         template_sheet = 'TPL'
                                         data           = NEW ty_data(
                                           doc_title = `Hello`
                                           lines     = VALUE #( ( item_name = `Item1` qty = 5 )
                                                                ( item_name = `Item2` qty = 7 ) ) ) ) )
      IMPORTING ev_content  = DATA(lv_content)
                ev_error    = DATA(lv_error) ).
    cl_abap_unit_assert=>assert_initial( lv_error ).

    DATA(lo_zip) = NEW cl_abap_zip( ).
    lo_zip->load( lv_content ).
    lo_zip->get( EXPORTING name    = 'xl/worksheets/exlib_sheet1.xml'
                 IMPORTING content = lv_sheet ).
    DATA(lv_xml) = cl_abap_conv_codepage=>create_in( )->convert( lv_sheet ).

    " Hai dòng dữ liệu, chân trang dời từ dòng 3 xuống 4, không còn tag nào
    cl_abap_unit_assert=>assert_char_cp( act = lv_xml exp = `*Hello*Item1*Item2*Footer*` ).
    cl_abap_unit_assert=>assert_true( xsdbool( find( val = lv_xml sub = `r="A4"` ) >= 0 ) ).
    cl_abap_unit_assert=>assert_equals( act = find( val = lv_xml sub = `${` ) exp = -1 ).
  ENDMETHOD.

  METHOD result_sheet_names_are_unique.
    DATA lv_workbook TYPE xstring.

    " Trùng tên sheet mẫu, trùng nhau (không phân biệt hoa thường) và tên trống
    zcl_ex_lib_xlsx=>render(
      EXPORTING iv_template = build_template( )
                it_sheets   = VALUE #( template_sheet = 'TPL'
                                       data           = NEW ty_data( )
                                       ( sheet_name = 'TPL' )
                                       ( sheet_name = 'A' )
                                       ( sheet_name = 'a' )
                                       ( sheet_name = '' ) )
      IMPORTING ev_content  = DATA(lv_content)
                ev_error    = DATA(lv_error) ).
    cl_abap_unit_assert=>assert_initial( lv_error ).

    DATA(lo_zip) = NEW cl_abap_zip( ).
    lo_zip->load( lv_content ).
    lo_zip->get( EXPORTING name    = 'xl/workbook.xml'
                 IMPORTING content = lv_workbook ).
    DATA(lv_xml) = cl_abap_conv_codepage=>create_in( )->convert( lv_workbook ).
    cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                         exp = `*name="TPL"*name="A"*name="a_2"*name="Data_4"*` ).
  ENDMETHOD.

  METHOD unknown_template_is_reported.
    zcl_ex_lib_xlsx=>render(
      EXPORTING iv_template = build_template( )
                it_sheets   = VALUE #( ( sheet_name     = 'Result'
                                         template_sheet = 'NOT_THERE'
                                         data           = NEW ty_data( ) ) )
      IMPORTING ev_error    = DATA(lv_error) ).
    cl_abap_unit_assert=>assert_not_initial( lv_error ).
  ENDMETHOD.

ENDCLASS.
