CLASS lhc_emailrecipientspall DEFINITION FINAL INHERITING FROM cl_abap_behavior_handler.
  PUBLIC SECTION.
    CONSTANTS:
      co_entity               TYPE abp_entity_name VALUE `ZI_EMAILRECIPIENTSPERS_S`,
      co_transport_object     TYPE mbc_cp_api=>indiv_transaction_obj_name VALUE `ZEMAILRECIPIENTSPERS`,
      co_authorization_entity TYPE abp_entity_name VALUE `ZI_EMAILRECIPIENTSPERS`.

  PRIVATE SECTION.
    METHODS:
      get_instance_features FOR INSTANCE FEATURES
        IMPORTING
                  keys   REQUEST requested_features FOR emailrecipientspall
        RESULT    result,
      selectcustomizingtransptreq FOR MODIFY
        IMPORTING
                  keys   FOR ACTION emailrecipientspall~selectcustomizingtransptreq
        RESULT    result,
      get_global_authorizations FOR GLOBAL AUTHORIZATION
        IMPORTING
        REQUEST requested_authorizations FOR emailrecipientspall
        RESULT result,
      edit FOR MODIFY
        IMPORTING
          keys FOR ACTION emailrecipientspall~edit.
ENDCLASS.

CLASS lhc_emailrecipientspall IMPLEMENTATION.
  METHOD get_instance_features.
    mbc_cp_api=>rap_bc_api( )->get_instance_features(
      transport_object   = co_transport_object
      entity             = co_entity
      keys               = REF #( keys )
      requested_features = REF #( requested_features )
      result             = REF #( result )
      failed             = REF #( failed )
      reported           = REF #( reported ) ).
  ENDMETHOD.
  METHOD selectcustomizingtransptreq.
    mbc_cp_api=>rap_bc_api( )->select_transport_action(
      entity   = co_entity
      keys     = REF #( keys )
      result   = REF #( result )
      mapped   = REF #( mapped )
      failed   = REF #( failed )
      reported = REF #( reported ) ).
  ENDMETHOD.
  METHOD get_global_authorizations.
    mbc_cp_api=>rap_bc_api( )->get_global_authorizations(
      entity                   = co_authorization_entity
      requested_authorizations = REF #( requested_authorizations )
      result                   = REF #( result )
      reported                 = REF #( reported ) ).
  ENDMETHOD.
  METHOD edit.
    mbc_cp_api=>rap_bc_api( )->get_default_transport_request(
      transport_object = co_transport_object
      entity           = co_entity
      keys             = REF #( keys )
      mapped           = REF #( mapped )
      failed           = REF #( failed )
      reported         = REF #( reported ) ).
  ENDMETHOD.
ENDCLASS.
CLASS lsc_emailrecipientspall DEFINITION FINAL INHERITING FROM cl_abap_behavior_saver.
  PROTECTED SECTION.
    METHODS:
      save_modified REDEFINITION.
ENDCLASS.

CLASS lsc_emailrecipientspall IMPLEMENTATION.
  METHOD save_modified.
    mbc_cp_api=>rap_bc_api( )->record_changes(
      transport_object = lhc_emailrecipientspall=>co_transport_object
      entity           = lhc_emailrecipientspall=>co_entity
      create           = REF #( create )
      update           = REF #( update )
      delete           = REF #( delete )
      reported         = REF #( reported ) ).
  ENDMETHOD.
ENDCLASS.
CLASS lhc_emailrecipientspers DEFINITION FINAL INHERITING FROM cl_abap_behavior_handler.
  PUBLIC SECTION.
    CONSTANTS:
      co_entity TYPE abp_entity_name VALUE `ZI_EMAILRECIPIENTSPERS`.

  PRIVATE SECTION.
    METHODS:
      validatedataconsistency FOR VALIDATE ON SAVE
        IMPORTING
          keys FOR emailrecipientspers~validatedataconsistency,
      get_global_features FOR GLOBAL FEATURES
        IMPORTING
        REQUEST requested_features FOR emailrecipientspers
        RESULT result,
      validatetransportrequest FOR VALIDATE ON SAVE
        IMPORTING
          keys_emailrecipientspall FOR emailrecipientspall~validatetransportrequest
          keys_emailrecipientspers FOR emailrecipientspers~validatetransportrequest.
ENDCLASS.

CLASS lhc_emailrecipientspers IMPLEMENTATION.
  METHOD validatedataconsistency.
    mbc_cp_api=>rap_bc_api( )->check_consistency(
      entity   = co_entity
      fields_not_initial = VALUE #( ( CONV #( 'Scenario' ) ) )
      keys     = REF #( keys )
      failed   = REF #( failed )
      reported = REF #( reported ) ).
  ENDMETHOD.
  METHOD get_global_features.
    mbc_cp_api=>rap_bc_api( )->get_global_features(
      transport_object   = lhc_emailrecipientspall=>co_transport_object
      entity             = co_entity
      requested_features = REF #( requested_features )
      result             = REF #( result )
      reported           = REF #( reported ) ).
  ENDMETHOD.
  METHOD validatetransportrequest.
    mbc_cp_api=>rap_bc_api( )->validate_transport_request(
      transport_object = lhc_emailrecipientspall=>co_transport_object
      entity           = lhc_emailrecipientspall=>co_entity
      validation_keys  = VALUE #( ( REF #( keys_emailrecipientspall ) )
                                  ( REF #( keys_emailrecipientspers ) ) )
      failed           = REF #( failed )
      reported         = REF #( reported ) ).
  ENDMETHOD.
ENDCLASS.
