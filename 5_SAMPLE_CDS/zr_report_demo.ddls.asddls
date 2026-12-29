@AbapCatalog.viewEnhancementCategory: [ #NONE ]
@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: 'Report library - Demo'
@Metadata.ignorePropagatedAnnotations: true
@ObjectModel.usageType: { serviceQuality: #X, sizeCategory: #S, dataClass: #MIXED }
/* KietNT21/29.12.2026/Add - app mẫu dùng CDS view: nối tệp vào dòng ngay trong CDS,
   nên không có query provider và không gọi FILL_ROWS.
   Khóa ghép: nối các trường bằng dấu |, đúng thứ tự KEY_FIELDS của C_ATTACHMENT, vd
     on File.DocumentId = concat( concat( Report.CompanyCode, '|' ), Report.AccountingDocument )
   Phải là join: association không nhận biểu thức concat khi dùng ngay trong view này. */
define root view entity ZR_REPORT_DEMO
  as select from ZI_REPORT_DEMO as Report

    // Hai hằng phải trùng ZCL_REPORT_DEMO_CDS=>C_ATTACHMENT
    left outer to one join ZI_ATTACHMENT_LINE as File
      on  File.ModuleObject = 'DEMO'
      and File.AppID        = 'REPORT_DEMO_CDS'
      and File.DocumentId   = Report.LanguageISO
{
  key Report.LanguageISO,
      Report.LanguageName,
      Report.CountryCount,

      // Khối tệp trên dòng: tên 3 trường cố định theo ZCL_ATTACHMENT_LINE, app khác chép nguyên khối
      @Semantics.largeObject: { fileName: 'Filename', mimeType: 'Mimetype',
                                contentDispositionPreference: #ATTACHMENT, acceptableMimeTypes: [ '*' ] }
      File.Attachment as Attachment,
      File.Filename   as Filename,
      @Semantics.mimeType: true
      File.Mimetype   as Mimetype
}
