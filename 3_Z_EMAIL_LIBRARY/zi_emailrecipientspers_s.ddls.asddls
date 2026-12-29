@EndUserText.label: 'Email recipients per scenario Singleton'
@AccessControl.authorizationCheck: #NOT_REQUIRED
@Semantics.valueRange.maximum: '1'
@ObjectModel.semanticKey: [ 'SingletonID' ]
@UI: {
  headerInfo: {
    typeName: 'EmailRecipientsPAll'
  }
}
define root view entity ZI_EmailRecipientsPerS_S
  as select from I_Language
    left outer join ZTB_BC_EMLRCPT on 0 = 0
  association [0..*] to I_ABAPTransportRequestText as _ABAPTransportRequestText on $projection.TransportRequestID = _ABAPTransportRequestText.TransportRequestID
  composition [0..*] of ZI_EmailRecipientsPerS as _EmailRecipientsPerS
{
  @UI.facet: [ {
    id: 'EmailRecipientsPerS', 
    purpose: #STANDARD, 
    type: #LINEITEM_REFERENCE, 
    label: 'Email recipients per scenario', 
    position: 1 , 
    targetElement: '_EmailRecipientsPerS'
  } ]
  @UI.lineItem: [ {
    position: 1 
  } ]
  key 1 as SingletonID,
  _EmailRecipientsPerS,
  @UI.hidden: true
  max( ZTB_BC_EMLRCPT.CHANGED_AT ) as LastChangedAtMax,
  @ObjectModel.text.association: '_ABAPTransportRequestText'
  @UI.identification: [ {
    position: 1 , 
    type: #WITH_INTENT_BASED_NAVIGATION, 
    semanticObjectAction: 'manage'
  } ]
  @Consumption.semanticObject: 'CustomizingTransport'
  cast( '' as SXCO_TRANSPORT) as TransportRequestID,
  _ABAPTransportRequestText
}
where I_Language.Language = $session.system_language
