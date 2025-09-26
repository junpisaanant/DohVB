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

Private mSupplierID As String
Private mSupplierCode As String
Private mSupplierName As String
Private mAddress As String
Private mProvinceID As String
Private mProvinceName As String
Private mPostCode As String
Private mPhone As String
Private mFax As String
Private mRemark As String
Private mStatus As String

Private mGFMISBookNo As String
Private mGFMISBookName As String
Private mGFMISBankName As String

Public Property Let P_SUPPLIER_ID(value As String)
   mSupplierID = value
End Property

Public Property Get P_SUPPLIER_ID() As String
   P_SUPPLIER_ID = mSupplierID
End Property

Public Property Let P_SUPPLIER_CODE(value As String)
   mSupplierCode = value
End Property

Public Property Get P_SUPPLIER_CODE() As String
   P_SUPPLIER_CODE = mSupplierCode
End Property

Public Property Let P_SUPPLIER_NAME(value As String)
   mSupplierName = value
End Property

Public Property Get P_SUPPLIER_NAME() As String
   P_SUPPLIER_NAME = mSupplierName
End Property

Public Property Let P_ADDRESS(value As String)
   mAddress = value
End Property

Public Property Get P_ADDRESS() As String
   P_ADDRESS = mAddress
End Property

Public Property Let P_PROVINCE_ID(value As String)
   mProvinceID = value
End Property

Public Property Get P_PROVINCE_ID() As String
   P_PROVINCE_ID = mProvinceID
End Property

Public Property Let P_PROVINCE_NAME(value As String)
   mProvinceName = value
End Property

Public Property Get P_PROVINCE_NAME() As String
   P_PROVINCE_NAME = mProvinceName
End Property

Public Property Let P_POST_CODE(value As String)
   mPostCode = value
End Property

Public Property Get P_POST_CODE() As String
   P_POST_CODE = mPostCode
End Property

Public Property Let P_PHONE(value As String)
   mPhone = value
End Property

Public Property Get P_PHONE() As String
   P_PHONE = mPhone
End Property

Public Property Let P_FAX(value As String)
   mFax = value
End Property

Public Property Get P_FAX() As String
   P_FAX = mFax
End Property

Public Property Let P_REMARK(value As String)
   mRemark = value
End Property

Public Property Get P_REMARK() As String
   P_REMARK = mRemark
End Property

Public Property Let P_STATUS(value As String)
   mStatus = value
End Property

Public Property Get P_STATUS() As String
   P_STATUS = mStatus
End Property

Public Property Let P_GFMIS_BOOK_NO(value As String)
   mGFMISBookNo = value
End Property
Public Property Get P_GFMIS_BOOK_NO() As String
   P_GFMIS_BOOK_NO = mGFMISBookNo
End Property

Public Property Let P_GFMIS_BOOK_NAME(value As String)
   mGFMISBookName = value
End Property
Public Property Get P_GFMIS_BOOK_NAME() As String
   P_GFMIS_BOOK_NAME = mGFMISBookName
End Property

Public Property Let P_GFMIS_BANK_NAME(value As String)
   mGFMISBankName = value
End Property
Public Property Get P_GFMIS_BANK_NAME() As String
   P_GFMIS_BANK_NAME = mGFMISBankName
End Property

Public Property Get P_FULL_ADDRESS() As String
   P_FULL_ADDRESS = mAddress & " " & mProvinceName
End Property

