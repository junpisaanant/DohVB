VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsEmergencyRepair"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_EmRepairID As Long
Private m_OrgID As Long
Private m_BudgetType As String
Private m_DOHNO As Long
Private m_RepairTypeID As Long
Private m_EqSystemID As Long
Private m_DocNo As String
Private m_DocDate As String
Private m_Amount As Long
Private m_Desc As String
Private m_Remark As String
Private m_CrUser As String
Private m_CrDate As String
Private m_UUser As String
Private m_UDate As String

Public Property Let EmRepairID(ByVal pData As Long)
   m_EmRepairID = pData
End Property

Public Property Get EmRepairID() As Long
   EmRepairID = m_EmRepairID
End Property

Public Property Let OrgID(ByVal pData As Long)
   m_OrgID = pData
End Property

Public Property Get OrgID() As Long
   OrgID = m_OrgID
End Property

Public Property Let BudgetType(ByVal pData As String)
   m_BudgetType = pData
End Property

Public Property Get BudgetType() As String
   BudgetType = m_BudgetType
End Property

Public Property Let DOHNO(ByVal pData As Long)
   m_DOHNO = pData
End Property

Public Property Get DOHNO() As Long
   DOHNO = m_DOHNO
End Property

Public Property Let RepairTypeID(ByVal pData As Long)
   m_RepairTypeID = pData
End Property

Public Property Get RepairTypeID() As Long
   RepairTypeID = m_RepairTypeID
End Property

Public Property Let EqSystemID(ByVal pData As Long)
   m_EqSystemID = pData
End Property

Public Property Get EqSystemID() As Long
   EqSystemID = m_EqSystemID
End Property

Public Property Let DocNo(ByVal pData As String)
   m_DocNo = pData
End Property

Public Property Get DocNo() As String
   DocNo = m_DocNo
End Property

Public Property Let DocDate(ByVal pData As String)
   m_DocDate = pData
End Property

Public Property Get DocDate() As String
   DocDate = m_DocDate
End Property

Public Property Let Amount(ByVal pData As Long)
   m_Amount = pData
End Property

Public Property Get Amount() As Long
   Amount = m_Amount
End Property

Public Property Let Desc(ByVal pData As String)
   m_Desc = pData
End Property

Public Property Get Desc() As String
   Desc = m_Desc
End Property

Public Property Let Remark(ByVal pData As String)
   m_Remark = pData
End Property

Public Property Get Remark() As String
   Remark = m_Remark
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


