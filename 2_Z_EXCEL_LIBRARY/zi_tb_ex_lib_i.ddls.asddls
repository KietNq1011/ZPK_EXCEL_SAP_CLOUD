@AbapCatalog.viewEnhancementCategory: [#NONE]
@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: 'Excel Template Library - Items'
@Metadata.ignorePropagatedAnnotations: true
define view entity ZI_TB_EX_LIB_I
  as select from ztb_ex_lib_i
  association to parent ZI_TB_EX_LIB_H as _Header on $projection.ExcelId = _Header.ExcelId
{
  key excel_id              as ExcelId,
  key version               as Version,
      file_name             as FileName,
      mime_type             as MimeType,
      file_content          as FileContent,
      file_size             as FileSize,
      reason_ver_upgrd      as ReasonVerUpgrd,


      @Semantics.user.createdBy: true
      created_by            as createdBy,

      @Semantics.systemDateTime.createdAt: true
      created_at            as createdAt,

      @Semantics.systemDateTime.lastChangedAt: true
      last_changed_at        as lastChangedAt,

      @Semantics.user.lastChangedBy: true
      last_changed_by       as lastChangedBy,

      @Semantics.user.localInstanceLastChangedBy: true
      local_last_changed_by as localLastChangedBy,

      @Semantics.systemDateTime.localInstanceLastChangedAt: true
      local_last_changed_at as localLastChangedAt,

      _Header
}
