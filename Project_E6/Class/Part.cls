VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPart"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_PartID As Long
Private m_PartCode As String
Private m_PartName As String
Private m_PartTypeID As Long
Private m_PartTypeCode As String
Private m_PartTypeName As String
Private m_UnitID As Long
Private m_UnitCode As String
Private m_UnitName As String
Private m_PartSize As String
Private m_MakeID As Long
Private m_MakeCode As String
Private m_MakeName As String
Private m_PartModel As String
Private m_Remark As String
Private m_Status As String
Private m_CreateOrgID As Long
Private m_CreateOrgCode As String
Private m_CreateOrgName As String
Private m_CrUser As String
Private m_CrDate As String
Private m_UUser As String
Private m_UDate As String
Private m_FlagFuel As String
Private m_PetrolGradeCode As String
Private m_PetrolGradeOrder As String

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

Public Property Let PartSize(ByVal pData As String)
   m_PartSize = pData
End Property

Public Property Get PartSize() As String
   PartSize = m_PartSize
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

Public Property Let PartModel(ByVal pData As String)
   m_PartModel = pData
End Property

Public Property Get PartModel() As String
   PartModel = m_PartModel
End Property

Public Property Let REMARK(ByVal pData As String)
   m_Remark = pData
End Property

Public Property Get REMARK() As String
   REMARK = m_Remark
End Property

Public Property Let status(ByVal pData As String)
   m_Status = pData
End Property

Public Property Get status() As String
   status = m_Status
End Property

Public Property Let CreateOrgID(ByVal pData As Long)
   m_CreateOrgID = pData
End Property

Public Property Get CreateOrgID() As Long
   CreateOrgID = m_CreateOrgID
End Property

Public Property Let CreateOrgCode(ByVal pData As String)
   m_CreateOrgCode = pData
End Property

Public Property Get CreateOrgCode() As String
   CreateOrgCode = m_CreateOrgCode
End Property

Public Property Let CreateOrgName(ByVal pData As String)
   m_CreateOrgName = pData
End Property

Public Property Get CreateOrgName() As String
   CreateOrgName = m_CreateOrgName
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
Public Property Let FlagFuel(ByVal pData As String)
   m_FlagFuel = pData
End Property

Public Property Get FlagFuel() As String
   FlagFuel = m_FlagFuel
End Property

Public Property Let PetrolGradeCode(ByVal pData As String)
   m_PetrolGradeCode = pData
End Property

Public Property Get PetrolGradeCode() As String
   PetrolGradeCode = m_PetrolGradeCode
End Property

Public Property Let PetrolGradeOrder(ByVal pData As String)
   m_PetrolGradeOrder = pData
End Property

Public Property Get PetrolGradeOrder() As String
   PetrolGradeOrder = m_PetrolGradeOrder
End Property
