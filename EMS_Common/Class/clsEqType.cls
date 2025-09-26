VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsEqType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mEqTypeID As String
Private mEqTypeCode As String
Private mEqTypeName As String
Private mProductType As Enum_EqProductType
Private mRemark As String
Private mUseFlag As String
Private mCreateUser As String
Private mCreateDatetime As String
Private mUpdateUser As String
Private mUpdateDatetime As String

'=================================================

Public Property Let P_EQ_TYPE_ID(pData As String)
   mEqTypeID = pData
End Property

Public Property Get P_EQ_TYPE_ID() As String
   P_EQ_TYPE_ID = mEqTypeID
End Property

Public Property Let P_EQ_TYPE_CODE(pData As String)
   mEqTypeCode = pData
End Property

Public Property Get P_EQ_TYPE_CODE() As String
   P_EQ_TYPE_CODE = mEqTypeCode
End Property

Public Property Let P_EQ_TYPE_NAME(pData As String)
   mEqTypeName = pData
End Property

Public Property Get P_EQ_TYPE_NAME() As String
   P_EQ_TYPE_NAME = mEqTypeName
End Property

Public Property Let P_PRODUCT_TYPE(pData As Enum_EqProductType)
   mProductType = pData
End Property

Public Property Get P_PRODUCT_TYPE() As Enum_EqProductType
   P_PRODUCT_TYPE = mProductType
End Property

Public Property Let P_REMARK(pData As String)
   mRemark = pData
End Property

Public Property Get P_REMARK() As String
   P_REMARK = mRemark
End Property

Public Property Get P_USE_FLAG() As String
   P_USE_FLAG = mUseFlag
End Property

Public Property Let P_USE_FLAG(pData As String)
   mUseFlag = pData
End Property

Public Property Get P_USE_FLAG_DESC() As String
   P_USE_FLAG_DESC = GetCondition(mUseFlag, "Y", "N", "ใช้งาน", "ยกเลิก")
End Property

Public Property Let P_CREATE_USER(pData As String)
   mCreateUser = pData
End Property

Public Property Get P_CREATE_USER() As String
   P_CREATE_USER = mCreateUser
End Property

Public Property Let P_CREATE_DATETIME(pData As String)
   mCreateDatetime = pData
End Property

Public Property Get P_CREATE_DATETIME() As String
   P_CREATE_DATETIME = mCreateDatetime
End Property

Public Property Let P_UPDATE_USER(pData As String)
   mUpdateUser = pData
End Property

Public Property Get P_UPDATE_USER() As String
   P_UPDATE_USER = mUpdateUser
End Property

Public Property Let P_UPDATE_DATETIME(pData As String)
   mUpdateDatetime = pData
End Property

Public Property Get P_UPDATE_DATETIME() As String
   P_UPDATE_DATETIME = mUpdateDatetime
End Property
