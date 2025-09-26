VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF126"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "F126"

Private trans_id As String
Private DOC_NO As String
Private DOC_DATE As String
Private DOH_NO As String
Private DOC_TYPE As String

Private old_org_code As String
Private old_org_name As String
Private new_org_code As String
Private new_org_name As String
Private p126_audit_name As String
Private p126_audit_date As String
Private p126_audit_role As String
Private p126_acc_name As String
Private p126_acc_date As String
Private p126_acc_role As String
Private p126_sender_name As String
Private p126_sender_date As String
Private p126_sender_role As String
Private p126_store_name As String
Private p126_store_date As String
Private p126_store_role As String
Private p126_head_store_name  As String
Private p126_head_store_date As String
Private p126_head_store_role As String
Private p126_appr_name As String
Private p126_appr_date As String
Private p126_appr_role As String
Private p126_head_off_name As String
Private p126_head_off_date As String
Private p126_head_off_pos As String
Private p126_head_off_role As String
Private total_page As Long
Private current_page As Long
Private f104_no As String 'ใบเบิก
Private f104_date As String
Private f128_no As String 'ใบสั่งซื้อสั่งจ้าง
Private f128_date As String
Private other_doc_no As String 'เอกสารอื่นๆ
Private other_doc_date  As String
Private send_doc_no As String 'ใบส่งของผู้ขาย
Private send_doc_date As String
Private supplier_name As String
Private paymennt_period As String
Private bShowMoney As Boolean
Private bIsMachine As Boolean
Private bShowSummaryThai As Boolean
Private F126Detail As Collection
Private doc_copy As Long
Private totalPrice As String
Private noteErnAmt  As String

Public Property Get getDetailCount() As Long
   If F126Detail Is Nothing Then
      getDetailCount = 0
   Else
      getDetailCount = F126Detail.count
   End If
End Property

Public Property Get getPaymentPeriod() As String
   getPaymentPeriod = paymennt_period
End Property
Public Property Let setPaymentPeriod(value As String)
   paymennt_period = value
End Property

Public Property Get getDocCopy() As Long
   getDocCopy = doc_copy
End Property
Public Property Let setDocCopy(value As Long)
   doc_copy = value
End Property

Public Property Get getTransId() As String
   getTransId = trans_id
End Property
Public Property Let setTransId(value As String)
   trans_id = value
End Property

Public Property Get getDocNo() As String
   getDocNo = DOC_NO
End Property
Public Property Let setDocNo(value As String)
   DOC_NO = value
End Property

Public Property Get getDocDate() As String
   getDocDate = DOC_DATE
End Property
Public Property Let setDocDate(value As String)
   DOC_DATE = value
End Property

Public Property Get getDohNo() As String
   getDohNo = DOH_NO
End Property
Public Property Let setDohNo(value As String)
   DOH_NO = value
End Property

Public Property Get getDocType() As String
   getDocType = DOC_TYPE
End Property
Public Property Let setDocType(value As String)
   DOC_TYPE = value
End Property

Public Property Get getOldOrgCode() As String
   getOldOrgCode = old_org_code
End Property
Public Property Let setOldOrgCode(value As String)
   old_org_code = value
End Property

Public Property Get getOldOrgName() As String
   getOldOrgName = old_org_name
End Property
Public Property Let setOldOrgName(value As String)
   old_org_name = value
End Property

Public Property Get getNewOrgCode() As String
   getNewOrgCode = new_org_code
End Property
Public Property Let setNewOrgCode(value As String)
   new_org_code = value
End Property

Public Property Get getNewOrgName() As String
   getNewOrgName = new_org_name
End Property
Public Property Let setNewOrgName(value As String)
   new_org_name = value
End Property
Public Property Get getAuditName() As String
   getAuditName = p126_audit_name
End Property
Public Property Let setAuditName(value As String)
   p126_audit_name = value
End Property

Public Property Get getAuditDate() As String
   getAuditDate = p126_audit_date
End Property
Public Property Let setAuditDate(value As String)
   p126_audit_date = value
End Property


Public Property Get getAccName() As String
   getAccName = p126_acc_name
End Property
Public Property Let setAccName(value As String)
   p126_acc_name = value
End Property



Public Property Get getAccDate() As String
   getAccDate = p126_acc_date
End Property

Public Property Let setAccDate(value As String)
   p126_acc_date = value
End Property


Public Property Get getSenderName() As String
   getSenderName = p126_sender_name
End Property
Public Property Let setSenderName(value As String)
   p126_sender_name = value
End Property

Public Property Get getSenderDate() As String
   getSenderDate = p126_sender_date
End Property
Public Property Let setSenderDate(value As String)
   p126_sender_date = value
End Property

Public Property Get getStoreName() As String
   getStoreName = p126_store_name
End Property
Public Property Let setStoreName(value As String)
   p126_store_name = value
End Property
Public Property Get getStoreDate() As String
   getStoreDate = p126_store_date
End Property
Public Property Let setStoreDate(value As String)
   p126_store_date = value
End Property



Public Property Get getHeadStoreRole() As String
   getHeadStoreRole = p126_head_store_role
End Property

Public Property Let setHeadStoreRole(value As String)
   p126_head_store_role = value
End Property


Public Property Get getAuditRole() As String
   getAuditRole = p126_audit_role
End Property
Public Property Let setAuditRole(value As String)
   p126_audit_role = value
End Property

Public Property Get getAccRole() As String
   getAccRole = p126_acc_role
End Property
Public Property Let setAccRole(value As String)
   p126_acc_role = value
End Property


Public Property Get getSenderRole() As String
   getSenderRole = p126_sender_role
End Property
Public Property Let setSenderRole(value As String)
   p126_sender_role = value
End Property

Public Property Get getApprRole() As String
   getApprRole = p126_appr_role
End Property
Public Property Let setApprRole(value As String)
   p126_appr_role = value
End Property

Public Property Get getHeadOffRole() As String
   getHeadOffRole = p126_head_off_role
End Property
Public Property Let setHeadOffRole(value As String)
   p126_head_off_role = value
End Property

Public Property Get getStoreRole() As String
   getStoreRole = p126_store_role
End Property
Public Property Let setStoreRole(value As String)
   p126_store_role = value
End Property

Public Property Get getHeadStoreName() As String
   getHeadStoreName = p126_head_store_name
End Property
Public Property Let setHeadStoreName(value As String)
   p126_head_store_name = value
End Property


Public Property Get getHeadStoredate() As String
   getHeadStoredate = p126_head_store_date
End Property
Public Property Let setHeadStoredate(value As String)
   p126_head_store_date = value
End Property
Public Property Get getApprName() As String
   getApprName = p126_appr_name
End Property
Public Property Let setApprName(value As String)
   p126_appr_name = value
End Property

Public Property Get getApprDate() As String
   getApprDate = p126_appr_date
End Property
Public Property Let setApprDate(value As String)
   p126_appr_date = value
End Property

Public Property Get getHeadOffName() As String
   getHeadOffName = p126_head_off_name
End Property
Public Property Let setHeadOffName(value As String)
   p126_head_off_name = value
End Property
Public Property Get getHeadOffDate() As String
   getHeadOffDate = p126_head_off_date
End Property

Public Property Let setHeadOffPos(value As String)
   p126_head_off_pos = value
End Property
Public Property Get getHeadOffPos() As String
   getHeadOffPos = p126_head_off_pos
End Property

Public Property Let setHeadOffDate(value As String)
   p126_head_off_date = value
End Property
Public Property Get getTotalPage() As Long
   getTotalPage = total_page
End Property
Public Property Let setTotalPage(value As Long)
   total_page = value
End Property

Public Property Get getCurrentPage() As Long
   getCurrentPage = current_page
End Property
Public Property Let setCurrentPage(value As Long)
   current_page = value
End Property

Public Property Get getF104No() As String
   getF104No = f104_no
End Property
Public Property Let setF104No(value As String)
   f104_no = value
End Property
Public Property Get getF104Date() As String
   getF104Date = f104_date
End Property
Public Property Let setF104Date(value As String)
   f104_date = value
End Property

Public Property Get getF128No() As String
   getF128No = f128_no
End Property
Public Property Let setF128No(value As String)
   f128_no = value
End Property
Public Property Get getF128Date() As String
   getF128Date = f128_date
End Property
Public Property Let setF128Date(value As String)
   f128_date = value
End Property

Public Property Get getOtherDocNo() As String
   getOtherDocNo = other_doc_no
End Property
Public Property Let setOtherDocNo(value As String)
   other_doc_no = value
End Property
Public Property Get getOtherDocDate() As String
   getOtherDocDate = other_doc_date
End Property
Public Property Let setOtherDocDate(value As String)
   other_doc_date = value
End Property
Public Property Get getSendDocNo() As String
   getSendDocNo = send_doc_no
End Property
Public Property Let setSendDocNo(value As String)
   send_doc_no = value
End Property
Public Property Get getSendDocDate() As String
   getSendDocDate = send_doc_date
End Property
Public Property Let setSendDocDate(value As String)
   send_doc_date = value
End Property

Public Property Get getSupplierName() As String
   getSupplierName = supplier_name
End Property
Public Property Let setSupplierName(value As String)
   supplier_name = value
End Property
Public Property Get IsMachine() As Boolean
   IsMachine = bIsMachine
End Property
Public Property Let IsMachine(val As Boolean)
   bIsMachine = val
End Property

Public Property Get getTotalPrice() As String
   getTotalPrice = totalPrice
End Property
Public Property Let setTotalPrice(value As String)
   totalPrice = value
End Property

Public Property Get getNoteErnAmt() As String
   getNoteErnAmt = noteErnAmt
End Property
Public Property Let setNoteErnAmt(value As String)
   noteErnAmt = value
End Property

Public Property Get getIsShowMoney() As Boolean
   getIsShowMoney = bShowMoney
End Property
Public Property Let setIsShowMoney(value As Boolean)
   bShowMoney = value
End Property
'
'Public Property Get getIsShowSummaryThai() As Boolean
'   getIsShowSummaryThai = bShowSummaryThai
'End Property
'Public Property Let setIsShowSummaryThai(value As Boolean)
'   bShowSummaryThai = value
'End Property


Public Sub Initialize()
On Error GoTo ErrHandle
   Set F126Detail = New Collection

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Initialize")
   Err.Raise gErrhandler.LastErrNo, "Initialize", gErrhandler.LastErrMsg
End Sub
Public Sub AddDetail(value As clsF126Detail)
On Error GoTo ErrHandle
   
   Call F126Detail.Add(value)

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add")
   Err.Raise gErrhandler.LastErrNo, "Add", gErrhandler.LastErrMsg
End Sub

Public Function getDetail(Index As Long) As clsF126Detail
On Error GoTo ErrHandle

  Set getDetail = F126Detail(Index)
  
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getDetail")
   Err.Raise gErrhandler.LastErrNo, "getDetail", gErrhandler.LastErrMsg
End Function

