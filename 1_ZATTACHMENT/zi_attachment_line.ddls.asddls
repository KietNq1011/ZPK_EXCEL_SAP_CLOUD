@AbapCatalog.viewEnhancementCategory: [ #NONE ]
@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: 'Attachment - latest file per line'
@Metadata.ignorePropagatedAnnotations: true
@ObjectModel.usageType: { serviceQuality: #X, sizeCategory: #S, dataClass: #MIXED }
/* KietNT21/29.12.2026/Add - tệp mới nhất của mỗi dòng, để CDS view của app nối thẳng vào danh sách.
   Mỗi (ModuleObject, AppID, DocumentId) đúng một dòng, kể cả khi kho còn nhiều tệp cùng mã.
   App dùng custom entity thì không cần view này: gọi ZCL_ATTACHMENT_LINE=>FILL_ROWS. */
define view entity ZI_ATTACHMENT_LINE
  as select from    ztb_attachment_i as Item
    inner join      ztb_attachment   as Header on Header.uuid = Item.attachment_id
    left outer join ztb_attachment_i as Newer
      on  Newer.module_object = Item.module_object
      and Newer.app_id        = Item.app_id
      and Newer.document_id   = Item.document_id
      and (
           Newer.created_at    > Item.created_at
        or (
              Newer.created_at    = Item.created_at
          and Newer.attachment_id > Item.attachment_id
        )
      )
{
  key Item.module_object as ModuleObject,
  key Item.app_id        as AppID,
  key Item.document_id   as DocumentId,

      Header.attachment  as Attachment,
      Header.filename    as Filename,
      Header.mimetype    as Mimetype,
      Item.created_by    as CreatedBy,
      Item.created_at    as CreatedAt
}
where Newer.attachment_id is null
