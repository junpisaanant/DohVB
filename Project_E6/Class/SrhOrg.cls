VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSrhOrg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_Org_ID As Long
Private m_Org_Code As String
Private m_Org_Subcode As String
Private m_Org_Name As String
Private m_Org_Center As String
Private m_Org_Task As String
Private m_Org_Level As String
Private m_Status As String


Public Property Let Org_ID(ByVal pData As Long)
   m_Org_ID = pData
End Property

Public Property Get Org_ID() As Long
   Org_ID = m_Org_ID
End Property

Public Property Let Org_Code(ByVal pData As String)
   m_Org_Code = pData
End Property

Public Property Get Org_Code() As String
   Org_Code = m_Org_Code
End Property

Public Property Let Org_Subcode(ByVal pData As String)
   m_Org_Subcode = pData
End Property

Public Property Get Org_Subcode() As String
   Org_Subcode = m_Org_Subcode
End Property

Public Property Let Org_Name(ByVal pData As String)
   m_Org_Name = pData
End Property

Public Property Get Org_Name() As String
   Org_Name = m_Org_Name
End Property

Public Property Let Org_Center(ByVal pData As String)
   m_Org_Center = pData
End Property

Public Property Get Org_Center() As String
   Org_Center = m_Org_Center
End Property

Public Property Let Org_Task(ByVal pData As String)
   m_Org_Task = pData
End Property

Public Property Get Org_Task() As String
   Org_Task = m_Org_Task
End Property

Public Property Let Org_Level(ByVal pData As String)
   m_Org_Level = pData
End Property

Public Property Get Org_Level() As String
   Org_Level = m_Org_Level
End Property
Public Property Let Status(ByVal pData As String)
   m_Status = pData
End Property

Public Property Get Status() As String
   Status = m_Status
End Property


