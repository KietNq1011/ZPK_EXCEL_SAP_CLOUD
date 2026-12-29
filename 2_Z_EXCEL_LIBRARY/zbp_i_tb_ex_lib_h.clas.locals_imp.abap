CLASS lhc_zi_tb_ex_lib_i DEFINITION INHERITING FROM cl_abap_behavior_handler.

  PRIVATE SECTION.

    METHODS calculatefilesize FOR DETERMINE ON MODIFY
      IMPORTING keys FOR zi_tb_ex_lib_i~calculatefilesize.

ENDCLASS.

CLASS lhc_zi_tb_ex_lib_i IMPLEMENTATION.

  METHOD calculatefilesize.
    " 1. Đọc dữ liệu File Content của những dòng Item vừa được upload
    READ ENTITIES OF zi_tb_ex_lib_h IN LOCAL MODE
      ENTITY zi_tb_ex_lib_i
        FIELDS ( filecontent ) WITH CORRESPONDING #( keys )
      RESULT DATA(lt_items).

    " 2. Tính toán lại FileSize và cập nhật
    MODIFY ENTITIES OF zi_tb_ex_lib_h IN LOCAL MODE
      ENTITY zi_tb_ex_lib_i
        UPDATE
          FIELDS ( filesize )
          WITH VALUE #( FOR ls_item IN lt_items
                        " Hàm xstrlen() sẽ trả về dung lượng file tính bằng Bytes
                        ( %tky     = ls_item-%tky
                          filesize = xstrlen( ls_item-filecontent ) ) )
      REPORTED DATA(update_reported).

    " 3. Ghi nhận log nếu có lỗi (Tùy chọn)
    reported = CORRESPONDING #( DEEP update_reported ).
  ENDMETHOD.

ENDCLASS.

*"* use this source file for the definition and implementation of
*"* local helper classes, interface definitions and type
*"* declarations

CLASS lhc_zi_tb_ex_lib_h DEFINITION INHERITING FROM cl_abap_behavior_handler.
  PRIVATE SECTION.
    METHODS get_instance_authorizations FOR INSTANCE AUTHORIZATION
      IMPORTING keys REQUEST requested_authorizations FOR zi_tb_ex_lib_h RESULT result.
    METHODS get_global_authorizations FOR GLOBAL AUTHORIZATION
      IMPORTING REQUEST requested_authorizations FOR zi_tb_ex_lib_h RESULT result.
    METHODS earlynumbering_c_items FOR NUMBERING
      IMPORTING entities FOR CREATE zi_tb_ex_lib_h\_items.
    METHODS get_global_features FOR GLOBAL FEATURES
      IMPORTING REQUEST requested_features FOR zi_tb_ex_lib_h RESULT result.
    METHODS check_actvt
      IMPORTING iv_actvt       TYPE c
      RETURNING VALUE(rv_auth) TYPE abp_behv_auth.

    " ACTVT values of authorization object ZAU_FUNC
    CONSTANTS:
      BEGIN OF gc_actvt,
        create TYPE c LENGTH 2 VALUE '01',
        change TYPE c LENGTH 2 VALUE '02',
        delete TYPE c LENGTH 2 VALUE '06',
      END OF gc_actvt.
ENDCLASS.

CLASS lhc_zi_tb_ex_lib_h IMPLEMENTATION.
  METHOD get_instance_authorizations.
    " ZAU_FUNC has no instance field: one check per request, not per key
    DATA(lv_change) = check_actvt( gc_actvt-change ).
    DATA(lv_delete) = check_actvt( gc_actvt-delete ).
    result = VALUE #( FOR ls_key IN keys ( %tky         = ls_key-%tky
                                           %update      = lv_change
                                           %delete      = lv_delete
                                           %action-Edit = lv_change ) ).
  ENDMETHOD.
  METHOD get_global_authorizations.
    result-%create = check_actvt( gc_actvt-create ).
  ENDMETHOD.

  METHOD get_global_features.
    " global authorization alone leaves the Create button active: disable it for users without ACTVT 01
    result-%create = COND #( WHEN check_actvt( gc_actvt-create ) = if_abap_behv=>auth-allowed
                             THEN if_abap_behv=>fc-o-enabled
                             ELSE if_abap_behv=>fc-o-disabled ).
  ENDMETHOD.

  METHOD check_actvt.
    AUTHORITY-CHECK OBJECT 'ZAU_FUNC' ID 'ACTVT' FIELD iv_actvt.
    rv_auth = COND #( WHEN sy-subrc = 0 THEN if_abap_behv=>auth-allowed
                                        ELSE if_abap_behv=>auth-unauthorized ).
  ENDMETHOD.

  METHOD earlynumbering_c_items.
    " 1. Read existing items using EML Read-By-Association in local mode
    READ ENTITIES OF zi_tb_ex_lib_h IN LOCAL MODE
      ENTITY zi_tb_ex_lib_h BY \_items
        FIELDS ( excelid version )
        WITH VALUE #( FOR entity IN entities ( %tky = entity-%tky ) )
      RESULT DATA(lt_existing_items)
      FAILED DATA(lt_failed)
      REPORTED DATA(lt_reported).

    " 2. Process and determine the max version for each parent
    TYPES: BEGIN OF ty_max_ver,
             excel_id TYPE zi_tb_ex_lib_h-excelid,
             version  TYPE zi_tb_ex_lib_i-version,
           END OF ty_max_ver.
    DATA: lt_max_vers TYPE STANDARD TABLE OF ty_max_ver.
    FIELD-SYMBOLS: <ls_max_ver> TYPE ty_max_ver.

    LOOP AT lt_existing_items INTO DATA(ls_existing_item).
      UNASSIGN <ls_max_ver>.
      READ TABLE lt_max_vers ASSIGNING <ls_max_ver>
        WITH KEY excel_id = ls_existing_item-excelid.
      IF sy-subrc = 0.
        IF ls_existing_item-version > <ls_max_ver>-version.
          <ls_max_ver>-version = ls_existing_item-version.
        ENDIF.
      ELSE.
        APPEND VALUE #( excel_id = ls_existing_item-excelid version = ls_existing_item-version ) TO lt_max_vers.
      ENDIF.
    ENDLOOP.

    " 3. Assign Version sequentially for the new items in %target
    LOOP AT entities ASSIGNING FIELD-SYMBOL(<ls_entity>).
      UNASSIGN <ls_max_ver>.
      READ TABLE lt_max_vers ASSIGNING <ls_max_ver>
        WITH KEY excel_id = <ls_entity>-excelid.

      DATA(lv_current_max) = VALUE zi_tb_ex_lib_i-version( ).
      IF sy-subrc = 0.
        lv_current_max = <ls_max_ver>-version.
      ENDIF.

      LOOP AT <ls_entity>-%target ASSIGNING FIELD-SYMBOL(<ls_target>).
        lv_current_max = lv_current_max + 1.

        APPEND VALUE #( %cid      = <ls_target>-%cid
                        %is_draft = <ls_target>-%is_draft
                        excelid   = <ls_entity>-excelid
                        version   = lv_current_max ) TO mapped-zi_tb_ex_lib_i.
      ENDLOOP.

      IF <ls_max_ver> IS ASSIGNED.
        <ls_max_ver>-version = lv_current_max.
      ELSE.
        APPEND VALUE #( excel_id = <ls_entity>-excelid version = lv_current_max ) TO lt_max_vers.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.
ENDCLASS.
