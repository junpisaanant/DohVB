VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSupplier"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_SupID As Long
Private m_OrgID As Long
Private m_SupCode As String
Private m_SupName As String
Private m_Address As String
Private m_ProvinceID As Long
Private m_ProvinceName As String
Private m_PostCode As String
Private m_Phone As String
Private m_Fax As String
Private m_Remark As String
Private m_Status As String
Private m_CrUser As String
Private m_CrDate As String
Private m_UUser As String
Private m_UDate As String

Private m_PART_FLAG As String
Private m_OFF_MAT_FLAG As String
Private m_ASS_EG_FLAG As String
Private m_ASS_OFF_FLAG As String
Private m_GFMIS_CODE As String
Private m_TAX_ID As String
Private m_BOOK_NO As String
Private m_BOOK_NAME As String
Private m_BANK_NAME As String
Private m_ACC_REMARK As String
Private m_ACC_UPDATE_USER As String
Private m_ACC_UPDATE_DATETIME As String

Public Property Let partFlag(value As String)
   m_PART_FLAG = value
End Property
Public Property Get partFlag() As String
   partFlag = m_PART_FLAG
End Property

Public Property Let offMatFLag(value As String)
   m_OFF_MAT_FLAG = value
End Property
Public Property Get offMatFLag() As String
   offMatFLag = m_OFF_MAT_FLAG
End Property

Public Property Let assOffEGFlag(value As String)
   m_ASS_OFF_FLAG = value
End Property
Public Property Get assOffEGFlag() As String
   assOffEGFlag = m_ASS_OFF_FLAG
End Property

Public Property Let assOffFlag(value As String)
   m_ASS_OFF_FLAG = value
End Property
Public Property Get assOffFlag() As String
   assOffFlag = m_ASS_OFF_FLAG
End Property

Public Property Let gfmisCode(value As String)
   m_GFMIS_CODE = value
End Property
Public Property Get gfmisCode() As String
   gfmisCode = m_GFMIS_CODE
End Property

Public Property Let taxId(value As String)
   m_TAX_ID = value
End Property
Public Property Get taxId() As String
   taxId = m_TAX_ID
End Property

Public Property Let bookNo(value As String)
   m_BOOK_NO = value
End Property
Public Property Get bookNo() As String
   bookNo = m_BOOK_NO
End Property

Public Property Let bookName(value As String)
   m_BOOK_NAME = value
End Property
Public Property Get bookName() As String
   bookName = m_BOOK_NAME
End Property

Public Property Let bankName(value As String)
   m_BANK_NAME = value
End Property
Public Property Get bankName() As String
   bankName = m_BANK_NAME
End Property

Public Property Let accRemark(value As String)
   m_ACC_REMARK = value
End Property
Public Property Get accRemark() As String
   accRemark = m_ACC_REMARK
End Property
Public Property Let accUUser(value As String)
   m_ACC_UPDATE_USER = value
End Property
Public Property Get accUUser() As String
   accUUser = m_ACC_UPDATE_USER
End Property
Public Property Let accUDTM(value As String)
   m_ACC_UPDATE_DATETIME = value
End Property
Public Property Get accUDTM() As String
   accUDTM = m_ACC_UPDATE_DATETIME
End Property
Public Property Let SupID(ByVal pData As Long)
   m_SupID = pData
End Property

Public Property Get SupID() As Long
   SupID = m_SupID
End Property

Public Property Let orgId(ByVal pData As Long)
   m_OrgID = pData
End Property

Public Property Get orgId() As Long
   orgId = m_OrgID
End Property

Public Property Let SupCode(ByVal pData As String)
   m_SupCode = pData
End Property

Public Property Get SupCode() As String
   SupCode = m_SupCode
End Property

Public Property Let SupName(ByVal pData As String)
   m_SupName = pData
End Property

Public Property Get SupName() As String
   SupName = m_SupName
End Property

Public Property Let Address(ByVal pData As String)
   m_Address = pData
End Property

Public Property Get Address() As String
   Address = m_Address
End Property

Public Property Let ProvinceID(ByVal pData As Long)
   m_ProvinceID = pData
End Property

Public Property Get ProvinceID() As Long
   ProvinceID = m_ProvinceID
End Property
Public Property Let ProvinceName(ByVal pData As String)
   m_ProvinceName = pData
End Property

Public Property Get ProvinceName() As String
   ProvinceName = m_ProvinceName
End Property

Public Property Let PostCode(ByVal pData As String)
   m_PostCode = pData
End Property

Public Property Get PostCode() As String
   PostCode = m_PostCode
End Property

Public Property Let Phone(ByVal pData As String)
   m_Phone = pData
End Property

Public Property Get Phone() As String
   Phone = m_Phone
End Property

Public Property Let Fax(ByVal pData As String)
   m_Fax = pData
End Property

Public Property Get Fax() As String
   Fax = m_Fax
End Property

Public Property Let REMARK(ByVal pData As String)
   m_Remark = pData
End Property

Public Property Get REMARK() As String
   REMARK = m_Remark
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

Public Property Get FullSupplierAddress() As String
   FullSupplierAddress = m_Address & m_ProvinceName
End Property
