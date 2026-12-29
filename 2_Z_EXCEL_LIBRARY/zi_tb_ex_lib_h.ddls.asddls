@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: 'Excel Template Library - Header'
define root view entity ZI_TB_EX_LIB_H
  as select from ztb_ex_lib_h
  composition [0..*] of ZI_TB_EX_LIB_I as _Items
{
  key excel_id              as ExcelId,
      description           as Description,

      @Semantics.user.createdBy: true
      created_by            as createdBy,

      @Semantics.systemDateTime.createdAt: true
      created_at            as createdAt,

      @Semantics.systemDateTime.lastChangedAt: true
      last_changed_at       as lastChangedAt,

      @Semantics.user.lastChangedBy: true
      last_changed_by       as lastChangedBy,

      @Semantics.user.localInstanceLastChangedBy: true
      local_last_changed_by as localLastChangedBy,

      @Semantics.systemDateTime.localInstanceLastChangedAt: true
      local_last_changed_at as localLastChangedAt,

      _Items
}
