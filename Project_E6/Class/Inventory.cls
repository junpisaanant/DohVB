VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsInventory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_InvID As Long
Private m_PartID As Long
Private m_PartCode As String
Private m_PartName As String
Private m_PartTypeID As Long
Private m_PartTypeCode As String
Private m_PartTypeName As String
Private m_UnitID As Long
Private m_UnitCode As String
Private m_UnitName As String
Private m_MakeID As Long
Private m_MakeCode As String
Private m_MakeName As String
Private m_PartSize As String
Private m_PartModel  As String
Private m_OrgID As Long
Private m_BudgetType As String
Private m_Warehouse As String
Private m_Lower As Long
Private m_Upper As Long
Private m_LastJournal As String
Private m_LastPayDate As String
Private m_LastPayID As Long
Private m_LastBalForward As Long
Private m_BalForward As Long
Private m_TotStock As Long
Private m_AvaliableStock As Long
Private m_Remark As String
Private m_Status As String
Private m_CrUser As String
Private m_CrDate As String
Private m_UUser As String
Private m_UDate As String

Public Property Let InvID(ByVal pData As Long)
   m_InvID = pData
End Property

Public Property Get InvID() As Long
   InvID = m_InvID
End Property

Public Property Let PartID(ByVal pData As Long)
   m_PartID = pData
End Property

Public Property Get PartID() As Long
   PartID = m_PartID
End Property

Public Property Let PartCode(ByVal pData As String)
   m_PartCode = pData
End Property

Public Property Get PartCode() As String
   PartCode = m_PartCode
End Property

Public Property Let PartName(ByVal pData As String)
   m_PartName = pData
End Property

Public Property Get PartName() As String
   PartName = m_PartName
End Property

Public Property Let PartTypeID(ByVal pData As Long)
   m_PartTypeID = pData
End Property

Public Property Get PartTypeID() As Long
   PartTypeID = m_PartTypeID
End Property

Public Property Let PartTypeCode(ByVal pData As String)
   m_PartTypeCode = pData
End Property

Public Property Get PartTypeCode() As String
   PartTypeCode = m_PartTypeCode
End Property

Public Property Let PartTypeName(ByVal pData As String)
   m_PartTypeName = pData
End Property

Public Property Get PartTypeName() As String
   PartTypeName = m_PartTypeName
End Property

Public Property Let UnitID(ByVal pData As Long)
   m_UnitID = pData
End Property

Public Property Get UnitID() As Long
   UnitID = m_UnitID
End Property

Public Property Let UnitCode(ByVal pData As String)
   m_UnitCode = pData
End Property

Public Property Get UnitCode() As String
   UnitCode = m_UnitCode
End Property

Public Property Let UnitName(ByVal pData As String)
   m_UnitName = pData
End Property

Public Property Get UnitName() As String
   UnitName = m_UnitName
End Property

Public Property Let MakeID(ByVal pData As Long)
   m_MakeID = pData
End Property

Public Property Get MakeID() As Long
   MakeID = m_MakeID
End Property

Public Property Let MakeCode(ByVal pData As String)
   m_MakeCode = pData
End Property

Public Property Get MakeCode() As String
   MakeCode = m_MakeCode
End Property

Public Property Let MakeName(ByVal pData As String)
   m_MakeName = pData
End Property

Public Property Get MakeName() As String
   MakeName = m_MakeName
End Property

Public Property Let PartSize(ByVal pData As String)
   m_PartSize = pData
End Property

Public Property Get PartSize() As String
   PartSize = m_PartSize
End Property

Public Property Let PartModel(ByVal pData As String)
   m_PartModel = pData
End Property

Public Property Get PartModel() As String
   PartModel = m_PartModel
End Property

Public Property Let OrgID(ByVal pData As Long)
   m_OrgID = pData
End Property

Public Property Get OrgID() As Long
   OrgID = m_PartID
End Property

Public Property Let BudgetType(ByVal pData As String)
   m_BudgetType = pData
End Property

Public Property Get BudgetType() As String
   BudgetType = m_BudgetType
End Property

Public Property Let Warehouse(ByVal pData As String)
   m_Warehouse = pData
End Property

Public Property Get Warehouse() As String
   Warehouse = m_Warehouse
End Property

Public Property Let Lower(ByVal pData As Long)
   m_Lower = pData
End Property

Public Property Get Lower() As Long
   Lower = m_Lower
End Property

Public Property Let Upper(ByVal pData As Long)
   m_Upper = pData
End Property

Public Property Get Upper() As Long
   Upper = m_Upper
End Property

Public Property Let LastJournal(ByVal pData As String)
   m_LastJournal = pData
End Property

Public Property Get LastJournal() As String
   LastJournal = m_LastJournal
End Property

Public Property Let LastPayDate(ByVal pData As String)
   m_LastPayDate = pData
End Property

Public Property Get LastPayDate() As String
   LastPayDate = m_LastPayDate
End Property

Public Property Let LastPayID(ByVal pData As Long)
   m_LastPayID = pData
End Property

Public Property Get LastPayID() As Long
   LastPayID = m_LastPayID
End Property

Public Property Let LastBalForward(ByVal pData As Long)
   m_LastBalForward = pData
End Property

Public Property Get LastBalForward() As Long
   LastBalForward = m_LastBalForward
End Property

Public Property Let BalForward(ByVal pData As Long)
   m_BalForward = pData
End Property

Public Property Get BalForward() As Long
   BalForward = m_BalForward
End Property

Public Property Let TotStock(ByVal pData As Long)
   m_TotStock = pData
End Property

Public Property Get TotStock() As Long
   TotStock = m_TotStock
End Property

Public Property Let AvaliableStock(ByVal pData As Long)
   m_AvaliableStock = pData
End Property

Public Property Get AvaliableStock() As Long
   AvaliableStock = m_AvaliableStock
End Property

Public Property Let Remark(ByVal pData As String)
   m_Remark = pData
End Property

Public Property Get Remark() As String
   Remark = m_Remark
End Property

Public Property Let Status(ByVal pData As String)
   m_Status = pData
End Property

Public Property Get Status() As String
   Status = m_Status
End Property

Public Property Let CrUser(ByVal pData As String)
   m_CrUser = pData
End Property

Public Property Get CrUser() As String
   CrUser = m_CrUser
End Property

Public Property Let CrDate(ByVal pData As String)
   m_CrDate = pData
End Property

Public Property Get CrDate() As String
   CrDate = m_CrDate
End Property
Public Property Let UUser(ByVal pData As String)
   m_UUser = pData
End Property

Public Property Get UUser() As String
   UUser = m_UUser
End Property

Public Property Let UDate(ByVal pData As String)
   m_UDate = pData
End Property

Public Property Get UDate() As String
   UDate = m_UDate
End Property


