@EndUserText.label: 'Email recipients per scenario'
@AccessControl.authorizationCheck: #MANDATORY
@Metadata.allowExtensions: true
define view entity ZI_EmailRecipientsPerS
  as select from ZTB_BC_EMLRCPT
  association to parent ZI_EmailRecipientsPerS_S as _EmailRecipientsPAll on $projection.SingletonID = _EmailRecipientsPAll.SingletonID
{
  key SCENARIO as Scenario,
  key SEQ_NO as SeqNo,
  EMAIL as Email,
  RCPT_TYPE as RcptType,
  FILTER_VALUE as FilterValue,
  ACTIVE as Active,
  @Semantics.user.lastChangedBy: true
  CHANGED_BY as ChangedBy,
  @Semantics.systemDateTime.lastChangedAt: true
  CHANGED_AT as ChangedAt,
  @Semantics.systemDateTime.localInstanceLastChangedAt: true
  @Consumption.hidden: true
  LOCAL_LAST_CHANGED_AT as LocalLastChangedAt,
  @Consumption.hidden: true
  1 as SingletonID,
  _EmailRecipientsPAll
}
