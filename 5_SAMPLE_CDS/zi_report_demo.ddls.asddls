@AbapCatalog.viewEnhancementCategory: [ #NONE ]
@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: 'Report library - Demo, rows'
@Metadata.ignorePropagatedAnnotations: true
@ObjectModel.usageType: { serviceQuality: #X, sizeCategory: #S, dataClass: #MIXED }
/* KietNT21/29.12.2026/Add - số liệu của danh sách. App thật: thay bằng CDS báo cáo của app.
   Để riêng một tầng vì cột tệp (RAWSTRING) không được nằm trong view có GROUP BY. */
define view entity ZI_REPORT_DEMO
  as select from    I_CountryText  as Country
    inner join      I_Language     as Lang on Lang.Language = Country.Language
    left outer join I_LanguageText as Name
      on  Name.LanguageCode = Country.Language
      and Name.Language     = $session.system_language
{
  key Lang.LanguageISOCode as LanguageISO,
      Name.LanguageName    as LanguageName,
      count( * )           as CountryCount
}
group by
  Lang.LanguageISOCode,
  Name.LanguageName
