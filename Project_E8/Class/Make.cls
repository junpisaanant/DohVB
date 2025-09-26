VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsMake"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_MakeID As Long
Private m_MakeCode As String
Private m_MakeName As String
Private m_Remark As String
Private m_Status As String
Private m_CrUser As String
Private m_CrDate As String
Private m_UUser As String
Private m_UDate As String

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


