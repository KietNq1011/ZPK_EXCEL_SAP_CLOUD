@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: 'Excel Library - Items Projection'
@Metadata.ignorePropagatedAnnotations: true
@Metadata.allowExtensions: true
define view entity ZC_TB_EX_LIB_I
  as projection on ZI_TB_EX_LIB_I
{
  key ExcelId,
  key Version,
      FileName,
      MimeType,
      @Semantics.largeObject: {
          mimeType: 'MimeType',         // Trỏ đến field chứa loại file
          fileName: 'FileName',         // Trỏ đến field chứa tên file
          contentDispositionPreference: #ATTACHMENT // Ép trình duyệt tải về khi click
      }
      FileContent,
      FileSize,
      ReasonVerUpgrd,
      CreatedBy,
      CreatedAt,
      LastChangedAt,
      LastChangedBy,
      LocalLastChangedBy,
      LocalLastChangedAt,
      
      /* Associations */
      _Header : redirected to parent ZC_TB_EX_LIB_H
}
