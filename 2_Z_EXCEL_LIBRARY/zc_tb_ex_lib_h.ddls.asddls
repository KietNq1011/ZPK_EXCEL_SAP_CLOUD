@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: 'Excel Library - Header Projection'
@Metadata.allowExtensions: true
define root view entity ZC_TB_EX_LIB_H
  provider contract transactional_query
  as projection on ZI_TB_EX_LIB_H
{
  key ExcelId,
      Description,
      CreatedBy,
      CreatedAt,
      LastChangedAt,
      LastChangedBy,
      LocalLastChangedBy,
      LocalLastChangedAt,
      
      /* Associations */
      _Items : redirected to composition child ZC_TB_EX_LIB_I
}
