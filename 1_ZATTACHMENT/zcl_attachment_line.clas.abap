"! Gắn tệp vào dòng báo cáo - dùng chung cho mọi app (kho attachment ZR_ATTACHMENT)
"! KietNT21/29.12.2026/Add - không phụ thuộc app, loại tệp (Excel, PDF...) hay phần gửi mail.
"! Mỗi dòng giữ một tệp mới nhất, mọi người dùng thấy cùng một tệp. App cần làm:
"! - khai một hằng cấu hình kiểu ty_config (module, app, trường khóa của dòng);
"! - entity của danh sách có 3 trường tên cố định ATTACHMENT, FILENAME, MIMETYPE;
"! - action: dựng tệp -> replace -> set_files (trả dòng có tệp mới về màn hình);
"! - query provider: fill_rows trước khi trả dữ liệu.
CLASS zcl_attachment_line DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.
    TYPES:
      BEGIN OF ty_config,
        module_object TYPE zde_module_object, " vd SD
        app_id        TYPE zde_app_id,        " mã app, không dùng chung với app khác
        key_fields    TYPE string,            " trường khóa của dòng, cách nhau bởi dấu phẩy
      END OF ty_config.

    TYPES:
      BEGIN OF ty_file,
        document_id TYPE zde_document_id,     " từ build_document_id
        content     TYPE zde_attachment,
        filename    TYPE zr_attachment-filename,
        mimetype    TYPE zr_attachment-mimetype,
      END OF ty_file,
      tt_files TYPE STANDARD TABLE OF ty_file WITH EMPTY KEY.

    "! Mã của dòng = giá trị các trường khóa nối bằng dấu |, tối đa 50 ký tự.
    "! Trả rỗng khi thiếu trường khóa hoặc dài quá 50 ký tự (không cắt bớt để tránh trùng dòng)
    CLASS-METHODS build_document_id
      IMPORTING is_config             TYPE ty_config
                is_row                TYPE any
      RETURNING VALUE(rv_document_id) TYPE zde_document_id.

    "! Thay tệp của các dòng; rv_error khác rỗng = không lưu được.
    "! Chỉ dùng EML, KHÔNG commit: trong action của RAP thì pha save của request ghi DB;
    "! gọi ngoài RAP (job) thì người gọi tự COMMIT ENTITIES
    CLASS-METHODS replace
      IMPORTING is_config       TYPE ty_config
                it_files        TYPE tt_files
      RETURNING VALUE(rv_error) TYPE string.

    "! Điền tệp đang lưu trong kho vào các dòng (dùng trong query provider)
    CLASS-METHODS fill_rows
      IMPORTING is_config TYPE ty_config
      CHANGING  ct_rows   TYPE STANDARD TABLE.

    "! Điền tệp có sẵn trong bộ nhớ vào các dòng (dùng cho kết quả action, lúc tệp chưa ghi DB)
    CLASS-METHODS set_files
      IMPORTING is_config TYPE ty_config
                it_files  TYPE tt_files
      CHANGING  ct_rows   TYPE STANDARD TABLE.

  PROTECTED SECTION.
  PRIVATE SECTION.
    TYPES:
      BEGIN OF ty_document,
        document_id TYPE zde_document_id,
      END OF ty_document,
      tt_documents TYPE STANDARD TABLE OF ty_document WITH EMPTY KEY.

    CONSTANTS c_max_document_id TYPE i VALUE 50.
    CONSTANTS:
      BEGIN OF c_field,
        attachment TYPE string VALUE `ATTACHMENT`,
        filename   TYPE string VALUE `FILENAME`,
        mimetype   TYPE string VALUE `MIMETYPE`,
      END OF c_field.

    CLASS-METHODS read
      IMPORTING is_config       TYPE ty_config
                it_documents    TYPE tt_documents
      RETURNING VALUE(rt_files) TYPE tt_files.

    "! Gán một trường của dòng theo tên; dòng không có trường đó thì bỏ qua
    CLASS-METHODS set_field
      IMPORTING iv_name  TYPE string
                iv_value TYPE any
      CHANGING  cs_row   TYPE any.
ENDCLASS.



CLASS zcl_attachment_line IMPLEMENTATION.


  METHOD build_document_id.
    DATA lt_values TYPE string_table.

    SPLIT to_upper( condense( val = is_config-key_fields to = `` ) ) AT `,` INTO TABLE DATA(lt_names).
    LOOP AT lt_names INTO DATA(lv_name).
      ASSIGN COMPONENT lv_name OF STRUCTURE is_row TO FIELD-SYMBOL(<lv_value>).
      IF sy-subrc <> 0.
        RETURN.
      ENDIF.
      APPEND |{ <lv_value> }| TO lt_values.
    ENDLOOP.

    DATA(lv_document_id) = concat_lines_of( table = lt_values sep = `|` ).
    IF strlen( lv_document_id ) <= c_max_document_id.
      rv_document_id = lv_document_id.
    ENDIF.
  ENDMETHOD.


  METHOD replace.
    DATA lt_header TYPE TABLE FOR CREATE zr_attachment.
    DATA lt_item   TYPE TABLE FOR CREATE zr_attachment\_attachmentitem.

    IF it_files IS INITIAL.
      rv_error = `Không có tệp để gắn`.
      RETURN.
    ENDIF.

    " Kiểm đủ mọi tệp trước khi xóa tệp cũ
    LOOP AT it_files INTO DATA(ls_file).
      DATA(lv_index) = sy-tabix.
      IF ls_file-document_id IS INITIAL OR ls_file-filename IS INITIAL OR ls_file-content IS INITIAL.
        rv_error = |Tệp thứ { lv_index }: thiếu tên, nội dung, hoặc khóa dòng trống / dài quá { c_max_document_id } ký tự|.
        RETURN.
      ENDIF.
      APPEND VALUE #( %cid         = |H{ lv_index }|
                      moduleobject = is_config-module_object
                      appid        = is_config-app_id
                      attachment   = ls_file-content
                      filename     = ls_file-filename
                      mimetype     = ls_file-mimetype ) TO lt_header.
      APPEND VALUE #( %cid_ref = |H{ lv_index }|
                      %target  = VALUE #( ( %cid       = |I{ lv_index }|
                                            documentid = ls_file-document_id ) ) ) TO lt_item.
    ENDLOOP.

    SELECT attachmentid
      FROM zi_attachment( p_module_obj = @is_config-module_object,
                          p_app_id     = @is_config-app_id )
      FOR ALL ENTRIES IN @it_files
      WHERE documentid = @it_files-document_id
      INTO TABLE @DATA(lt_old).

    IF lt_old IS NOT INITIAL.
      MODIFY ENTITIES OF zr_attachment
        ENTITY attachment
          DELETE FROM VALUE #( FOR ls_old IN lt_old ( uuid = ls_old-attachmentid ) )
        FAILED DATA(ls_delete_failed).
      IF ls_delete_failed IS NOT INITIAL.
        rv_error = `Không thay được tệp cũ (có thể người khác đang gắn tệp cho cùng dòng), thử lại sau`.
        RETURN.
      ENDIF.
    ENDIF.

    MODIFY ENTITIES OF zr_attachment
      ENTITY attachment
        CREATE FIELDS ( moduleobject appid attachment filename mimetype )
        WITH lt_header
      ENTITY attachment
        CREATE BY \_attachmentitem FIELDS ( documentid )
        WITH lt_item
      FAILED DATA(ls_create_failed).
    IF ls_create_failed IS NOT INITIAL.
      rv_error = `Không lưu được tệp vào kho attachment (ZR_ATTACHMENT)`.
    ENDIF.
  ENDMETHOD.


  METHOD fill_rows.
    DATA lt_documents TYPE tt_documents.

    LOOP AT ct_rows ASSIGNING FIELD-SYMBOL(<ls_row>).
      DATA(lv_document_id) = build_document_id( is_config = is_config
                                                is_row    = <ls_row> ).
      IF lv_document_id IS NOT INITIAL.
        APPEND VALUE #( document_id = lv_document_id ) TO lt_documents.
      ENDIF.
    ENDLOOP.

    set_files( EXPORTING is_config = is_config
                         it_files  = read( is_config    = is_config
                                           it_documents = lt_documents )
               CHANGING  ct_rows   = ct_rows ).
  ENDMETHOD.


  METHOD set_files.
    DATA(lt_files) = it_files.
    SORT lt_files BY document_id.

    LOOP AT ct_rows ASSIGNING FIELD-SYMBOL(<ls_row>).
      DATA(lv_document_id) = build_document_id( is_config = is_config
                                                is_row    = <ls_row> ).
      IF lv_document_id IS INITIAL.
        CONTINUE.
      ENDIF.
      READ TABLE lt_files INTO DATA(ls_file)
           WITH KEY document_id = lv_document_id BINARY SEARCH.
      IF sy-subrc = 0.
        set_field( EXPORTING iv_name  = c_field-attachment
                             iv_value = ls_file-content
                   CHANGING  cs_row   = <ls_row> ).
        set_field( EXPORTING iv_name  = c_field-filename
                             iv_value = ls_file-filename
                   CHANGING  cs_row   = <ls_row> ).
        set_field( EXPORTING iv_name  = c_field-mimetype
                             iv_value = ls_file-mimetype
                   CHANGING  cs_row   = <ls_row> ).
      ENDIF.
    ENDLOOP.
  ENDMETHOD.


  METHOD read.
    IF it_documents IS INITIAL.
      RETURN.
    ENDIF.

    " Join với bảng nội bộ thay FOR ALL ENTRIES: cột tệp (RAWSTRING) không hợp với DISTINCT ngầm của FAE
    SELECT file~documentid, file~attachment, file~filename, file~mimetype, file~createdat
      FROM zi_attachment( p_module_obj = @is_config-module_object,
                          p_app_id     = @is_config-app_id ) AS file
      INNER JOIN @it_documents AS document ON document~document_id = file~documentid
      INTO TABLE @DATA(lt_found) ##ITAB_DB_SELECT.

    " Phòng hai người gắn cùng lúc cho một dòng: lấy tệp mới nhất
    SORT lt_found BY documentid ASCENDING createdat DESCENDING.
    DELETE ADJACENT DUPLICATES FROM lt_found COMPARING documentid.

    rt_files = VALUE #( FOR ls_found IN lt_found
                        ( document_id = ls_found-documentid
                          content     = ls_found-attachment
                          filename    = ls_found-filename
                          mimetype    = ls_found-mimetype ) ).
  ENDMETHOD.


  METHOD set_field.
    ASSIGN COMPONENT iv_name OF STRUCTURE cs_row TO FIELD-SYMBOL(<lv_field>).
    IF sy-subrc = 0.
      <lv_field> = iv_value.
    ENDIF.
  ENDMETHOD.
ENDCLASS.
