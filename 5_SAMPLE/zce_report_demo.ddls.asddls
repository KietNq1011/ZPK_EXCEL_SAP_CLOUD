@EndUserText.label: 'Report library - Demo'
@ObjectModel.query.implementedBy: 'ABAP:ZCL_CE_REPORT_DEMO'
@Metadata.allowExtensions: true
/* KietNT21/29.12.2026/Add - app mẫu của bộ core: mỗi dòng một ngôn ngữ, tệp Excel của dòng là
   danh sách quốc gia theo ngôn ngữ đó. Chỉ đọc CDS chuẩn, không cần dữ liệu dự án. */
define root custom entity ZCE_REPORT_DEMO
{
  key LanguageISO  : abap.char(2);
      LanguageName : abap.char(16);
      CountryCount : abap.int4;

      // Khối tệp trên dòng: tên 3 trường cố định theo ZCL_ATTACHMENT_LINE, app khác chép nguyên khối
      @Semantics.largeObject: { fileName: 'Filename', mimeType: 'Mimetype',
                                contentDispositionPreference: #ATTACHMENT, acceptableMimeTypes: [ '*' ] }
      @Consumption.filter.hidden: true
      Attachment   : zde_attachment;
      @Consumption.filter.hidden: true
      Filename     : abap.char(128);
      @Semantics.mimeType: true
      @Consumption.filter.hidden: true
      Mimetype     : abap.char(128);
}
