" Kiểm bộ dựng .xlsx với template tạo ngay trong bộ nhớ: không đọc DB
CLASS ltc_xlsx DEFINITION FINAL FOR TESTING
  DURATION SHORT
  RISK LEVEL HARMLESS.

  PRIVATE SECTION.
    TYPES:
      BEGIN OF ty_line,
        item_name  TYPE string,
        qty        TYPE i,
        due_date   TYPE d,
        group_name TYPE string,
      END OF ty_line,
      tt_lines TYPE STANDARD TABLE OF ty_line WITH EMPTY KEY,
      BEGIN OF ty_data,
        doc_title TYPE string,
        doc_date  TYPE d,
        lines     TYPE tt_lines,
      END OF ty_data.

    METHODS build_template
      RETURNING VALUE(rv_template) TYPE xstring.

    METHODS add_part
      IMPORTING io_zip  TYPE REF TO cl_abap_zip
                iv_name TYPE string
                iv_xml  TYPE string.

    " XML một phần của tệp dựng từ template với is_data
    METHODS render_part
      IMPORTING is_data       TYPE ty_data
                iv_part       TYPE string
      RETURNING VALUE(rv_xml) TYPE string.

    METHODS assert_contains
      IMPORTING iv_xml TYPE string
                iv_sub TYPE string.

    METHODS sheet_name_is_valid_for_excel FOR TESTING.
    METHODS header_and_lines_are_filled   FOR TESTING RAISING cx_static_check.
    METHODS result_sheet_names_are_unique FOR TESTING RAISING cx_static_check.
    METHODS unknown_template_is_reported  FOR TESTING RAISING cx_static_check.
    METHODS date_becomes_excel_date       FOR TESTING RAISING cx_static_check.
    METHODS template_date_format_is_kept  FOR TESTING RAISING cx_static_check.
    METHODS unusable_date_stays_text      FOR TESTING RAISING cx_static_check.
    METHODS equal_cells_are_merged        FOR TESTING RAISING cx_static_check.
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
      `<Override PartName="/xl/styles.xml" ` &&
      `ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` &&
      `</Types>` ).
    add_part( io_zip = lo_zip iv_name = `xl/workbook.xml` iv_xml =
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ` &&
      `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` &&
      `<sheets><sheet name="TPL" sheetId="1" r:id="rId1"/></sheets></workbook>` ).
    add_part( io_zip = lo_zip iv_name = `xl/_rels/workbook.xml.rels` iv_xml =
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` &&
      `<Relationship Id="rId1" ` &&
      `Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" ` &&
      `Target="worksheets/sheet1.xml"/>` &&
      `<Relationship Id="rId2" ` &&
      `Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" ` &&
      `Target="styles.xml"/></Relationships>` ).
    add_part( io_zip = lo_zip iv_name = `xl/worksheets/sheet1.xml` iv_xml =
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>` &&
      `<row r="1"><c r="A1" t="inlineStr"><is><t>${docTitle}</t></is></c>` &&
      `<c r="C1" s="1" t="inlineStr"><is><t>${docDate}</t></is></c></row>` &&
      `<row r="2"><c r="A2" t="inlineStr"><is><t>${table:lines.itemName}</t></is></c>` &&
      `<c r="B2" t="inlineStr"><is><t>${table:lines.qty}</t></is></c>` &&
      `<c r="C2" t="inlineStr"><is><t>${table:lines.dueDate}</t></is></c>` &&
      `<c r="D2" t="inlineStr"><is><t>${table:lines.groupName|merge}</t></is></c></row>` &&
      `<row r="3"><c r="A3" t="inlineStr"><is><t>Footer</t></is></c></row>` &&
      `</sheetData></worksheet>` ).
    " Style 0: General; style 1: đã có định dạng dd/mm/yyyy
    add_part( io_zip = lo_zip iv_name = `xl/styles.xml` iv_xml =
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` &&
      `<numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/></numFmts>` &&
      `<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` &&
      `<fills count="1"><fill><patternFill patternType="none"/></fill></fills>` &&
      `<borders count="1"><border/></borders>` &&
      `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` &&
      `<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>` &&
      `<xf numFmtId="164" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs>` &&
      `</styleSheet>` ).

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

  METHOD render_part.
    DATA lv_part TYPE xstring.

    zcl_ex_lib_xlsx=>render(
      EXPORTING iv_template = build_template( )
                it_sheets   = VALUE #( ( sheet_name     = 'Result'
                                         template_sheet = 'TPL'
                                         data           = NEW ty_data( is_data ) ) )
      IMPORTING ev_content  = DATA(lv_content)
                ev_error    = DATA(lv_error) ).
    cl_abap_unit_assert=>assert_initial( lv_error ).

    DATA(lo_zip) = NEW cl_abap_zip( ).
    lo_zip->load( lv_content ).
    lo_zip->get( EXPORTING name    = iv_part
                 IMPORTING content = lv_part ).
    rv_xml = cl_abap_conv_codepage=>create_in( )->convert( lv_part ).
  ENDMETHOD.

  METHOD assert_contains.
    cl_abap_unit_assert=>assert_true( act = xsdbool( find( val = iv_xml sub = iv_sub ) >= 0 )
                                      msg = |Không có { iv_sub }| ).
  ENDMETHOD.

  METHOD date_becomes_excel_date.
    DATA(ls_data) = VALUE ty_data( lines = VALUE #( ( due_date = '20261229' )
                                                    ( due_date = '19000301' )
                                                    ( ) ) ).
    DATA(lv_sheet)  = render_part( is_data = ls_data iv_part = `xl/worksheets/exlib_sheet1.xml` ).
    DATA(lv_styles) = render_part( is_data = ls_data iv_part = `xl/styles.xml` ).

    " Ô General: thêm đúng một style ngày ngắn (style 2) dùng cho mọi dòng; ngày trống -> ô trống
    assert_contains( iv_xml = lv_sheet  iv_sub = `<c r="C2" s="2"><v>46385</v></c>` ).
    assert_contains( iv_xml = lv_sheet  iv_sub = `<c r="C3" s="2"><v>61</v></c>` ).
    assert_contains( iv_xml = lv_sheet  iv_sub = `<c r="C4"/>` ).
    assert_contains( iv_xml = lv_styles iv_sub = `<cellXfs count="3">` ).
    assert_contains( iv_xml = lv_styles
                     iv_sub = `<xf numFmtId="14" applyNumberFormat="1" fontId="0" fillId="0" borderId="0"/></cellXfs>` ).
  ENDMETHOD.

  METHOD template_date_format_is_kept.
    DATA(ls_data) = VALUE ty_data( doc_date = '20261229' ).

    " C1 đã có dd/mm/yyyy: giữ style 1, không thêm style
    assert_contains( iv_xml = render_part( is_data = ls_data iv_part = `xl/worksheets/exlib_sheet1.xml` )
                     iv_sub = `<c r="C1" s="1"><v>46385</v></c>` ).
    assert_contains( iv_xml = render_part( is_data = ls_data iv_part = `xl/styles.xml` )
                     iv_sub = `<cellXfs count="2">` ).
  ENDMETHOD.

  METHOD unusable_date_stays_text.
    " Trước 01/03/1900 và ngày sai lịch: Excel không có số ngày tương ứng
    DATA(lv_sheet) = render_part( is_data = VALUE #( lines = VALUE #( ( due_date = '19000228' )
                                                                      ( due_date = |20261301| ) ) )
                                  iv_part = `xl/worksheets/exlib_sheet1.xml` ).
    assert_contains( iv_xml = lv_sheet iv_sub = `>1900-02-28</t>` ).
    assert_contains( iv_xml = lv_sheet iv_sub = `>2026-13-01</t>` ).
  ENDMETHOD.

  METHOD equal_cells_are_merged.
    DATA(lv_sheet) = render_part( is_data = VALUE #( lines = VALUE #( ( group_name = `A` )
                                                                      ( group_name = `B` )
                                                                      ( group_name = `B` )
                                                                      ( group_name = `B` )
                                                                      ( group_name = `A` ) ) )
                                  iv_part = `xl/worksheets/exlib_sheet1.xml` ).
    assert_contains( iv_xml = lv_sheet
                     iv_sub = `<mergeCells count="1"><mergeCell ref="D3:D5"/></mergeCells>` ).
  ENDMETHOD.

ENDCLASS.
