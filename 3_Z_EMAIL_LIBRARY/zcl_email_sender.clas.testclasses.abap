" Kiểm phần tự tính của ZCL_EMAIL_SENDER: không đọc DB, không gửi mail
CLASS ltc_email_sender DEFINITION FINAL FOR TESTING
  DURATION SHORT
  RISK LEVEL HARMLESS.

  PRIVATE SECTION.
    METHODS addresses_are_cleaned    FOR TESTING.
    METHODS excluded_address_removed FOR TESTING.
    METHODS mail_needs_recipient     FOR TESTING.
    METHODS mail_needs_subject       FOR TESTING.
    METHODS attachment_needs_name    FOR TESTING.
    METHODS complete_mail_is_valid   FOR TESTING.
ENDCLASS.


CLASS ltc_email_sender IMPLEMENTATION.

  METHOD addresses_are_cleaned.
    DATA(lt_result) = zcl_email_sender=>normalize_addresses(
      VALUE #( ( ` A@Example.com ` ) ( `a@example.com` ) ( `no-at-sign` ) ( `` ) ( `b@example.com` ) ) ).
    cl_abap_unit_assert=>assert_equals( act = lt_result
                                        exp = VALUE zcl_email_sender=>tt_addresses( ( `a@example.com` )
                                                                                    ( `b@example.com` ) ) ).
  ENDMETHOD.

  METHOD excluded_address_removed.
    cl_abap_unit_assert=>assert_initial(
      zcl_email_sender=>normalize_addresses( it_addresses = VALUE #( ( `a@example.com` ) )
                                             it_exclude   = VALUE #( ( `a@example.com` ) ) ) ).
  ENDMETHOD.

  METHOD mail_needs_recipient.
    cl_abap_unit_assert=>assert_not_initial( zcl_email_sender=>check( VALUE #( subject = `S` ) ) ).
  ENDMETHOD.

  METHOD mail_needs_subject.
    cl_abap_unit_assert=>assert_not_initial(
      zcl_email_sender=>check( VALUE #( to_list = VALUE #( ( `a@example.com` ) ) ) ) ).
  ENDMETHOD.

  METHOD attachment_needs_name.
    cl_abap_unit_assert=>assert_not_initial(
      zcl_email_sender=>check( VALUE #( to_list     = VALUE #( ( `a@example.com` ) )
                                        subject     = `S`
                                        attachments = VALUE #( ( content = '01' ) ) ) ) ).
  ENDMETHOD.

  METHOD complete_mail_is_valid.
    cl_abap_unit_assert=>assert_initial(
      zcl_email_sender=>check( VALUE #( to_list     = VALUE #( ( `a@example.com` ) )
                                        subject     = `S`
                                        attachments = VALUE #( ( filename = `f.xlsx` content = '01' ) ) ) ) ).
  ENDMETHOD.

ENDCLASS.
