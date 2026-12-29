@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: 'Report library - Demo'
@Metadata.allowExtensions: true
/* KietNT21/29.12.2026/Add */
define root view entity ZC_REPORT_DEMO
  provider contract transactional_query
  as projection on ZR_REPORT_DEMO
{
  key LanguageISO,
      LanguageName,
      CountryCount,
      @Consumption.filter.hidden: true
      Attachment,
      @Consumption.filter.hidden: true
      Filename,
      @Consumption.filter.hidden: true
      Mimetype
}
