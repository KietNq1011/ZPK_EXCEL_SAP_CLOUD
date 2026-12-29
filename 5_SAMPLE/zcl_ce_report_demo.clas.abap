"! App mẫu - query provider của ZCE_REPORT_DEMO (danh sách trên List Report)
"! KietNT21/29.12.2026/Add
CLASS zcl_ce_report_demo DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.
    INTERFACES if_rap_query_provider.

  PROTECTED SECTION.
  PRIVATE SECTION.
ENDCLASS.



CLASS zcl_ce_report_demo IMPLEMENTATION.


  METHOD if_rap_query_provider~select.
    DATA lt_language_range TYPE zcl_report_demo=>tt_language_range.
    DATA lt_sort_order     TYPE abap_sortorder_tab.
    DATA lt_page           TYPE zcl_report_demo=>tt_rows.

    " Đọc đủ thông tin của request, thiếu là RAP từ chối query
    DATA(lt_sort_elements) = io_request->get_sort_elements( ).
    DATA(lv_offset)        = io_request->get_paging( )->get_offset( ).
    DATA(lv_page_size)     = io_request->get_paging( )->get_page_size( ).

    TRY.
        DATA(lt_filters) = io_request->get_filter( )->get_as_ranges( ).
        LOOP AT lt_filters INTO DATA(ls_filter) WHERE name = 'LANGUAGEISO'.
          lt_language_range = CORRESPONDING #( ls_filter-range ).
        ENDLOOP.
      CATCH cx_rap_query_filter_no_range.
        " Bộ lọc không đổi được sang range: trả rỗng, không trả sai dữ liệu
        io_response->set_total_number_of_records( 0 ).
        io_response->set_data( lt_page ).
        RETURN.
    ENDTRY.

    DATA(lt_rows) = zcl_report_demo=>read_rows( lt_language_range ).
    IF io_request->is_total_numb_of_rec_requested( ).
      io_response->set_total_number_of_records( lines( lt_rows ) ).
    ENDIF.
    IF NOT io_request->is_data_requested( ).
      RETURN.
    ENDIF.

    " Khóa phụ cố định để các trang không chồng nhau
    lt_sort_order = VALUE #( FOR ls_sort IN lt_sort_elements
                             ( name = to_upper( ls_sort-element_name ) descending = ls_sort-descending ) ).
    APPEND VALUE #( name = 'LANGUAGEISO' ) TO lt_sort_order.
    SORT lt_rows BY (lt_sort_order).

    DATA(lv_from) = CONV i( lv_offset + 1 ).
    DATA(lv_to)   = COND i( WHEN lv_page_size = if_rap_query_paging=>page_size_unlimited
                            THEN lines( lt_rows )
                            ELSE nmin( val1 = lv_from - 1 + lv_page_size
                                       val2 = lines( lt_rows ) ) ).
    LOOP AT lt_rows INTO DATA(ls_row) FROM lv_from TO lv_to.
      APPEND ls_row TO lt_page.
    ENDLOOP.

    " Sau khi phân trang: chỉ đọc tệp của các dòng thực sự trả về
    zcl_attachment_line=>fill_rows( EXPORTING is_config = zcl_report_demo=>c_attachment
                                    CHANGING  ct_rows   = lt_page ).
    io_response->set_data( lt_page ).
  ENDMETHOD.
ENDCLASS.
