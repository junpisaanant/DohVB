VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsOfficeMat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mOfficeMatID As String
Private mOfficeMatCode As String
Private mOfficeMatName As String
Private mOfficeMatTypeID As String
Private mOfficeMatTypeCode As String
Private mOfficeMatTypeName As String
Private mUnitID As String
Private mUnitCode As String
Private mUnitShortName As String
Private mUnitName As String
Private mOfficeMatMakeID As String
Private mOfficeMatMakeCode As String
Private mOfficeMatMakeName As String
Private mOfficeMatSize As String
Private mLowerLimit As String
Private mUpperLimit As String
Private mRemark As String
Private mStatus As String

Private mWarehouse As String
Private mLastJournal As String
Private mBalForward As String
Private mAvailableStock As String
Private mTotalStock As String
Private mInOutStock As String
Private mNoneInOutStock As String
Private mInvRemark As String
Private mInvStatus As String
Private mCreateUser As String
Private mCreateDatetime As String
Private mUpdateUser As String
Private mUpdateDatetime As String

'--------------------------------------------------------------------------------------

Public Property Let P_WARE_HOUSE(pData As String)
   mWarehouse = pData
End Property

Public Property Get P_WARE_HOUSE() As String
   P_WARE_HOUSE = mWarehouse
End Property

Public Property Let P_LAST_JOURNAL(pData As String)
   mLastJournal = pData
End Property

Public Property Get P_LAST_JOURNAL() As String
   P_LAST_JOURNAL = mLastJournal
End Property

Public Property Let P_BAL_FORWARD(pData As String)
   mBalForward = pData
End Property

Public Property Get P_BAL_FORWARD() As String
   P_BAL_FORWARD = mBalForward
End Property

Public Property Let P_AVAILABLE_STOCK(pData As String)
   mAvailableStock = pData
End Property

Public Property Get P_AVAILABLE_STOCK() As String
   P_AVAILABLE_STOCK = mAvailableStock
End Property

Public Property Let P_TOTAL_STOCK(pData As String)
   mTotalStock = pData
End Property

Public Property Get P_TOTAL_STOCK() As String
   P_TOTAL_STOCK = mTotalStock
End Property

Public Property Let P_IN_OUT_STOCK(pData As String)
   mInOutStock = pData
End Property

Public Property Get P_IN_OUT_STOCK() As String
   P_IN_OUT_STOCK = mInOutStock
End Property

Public Property Let P_NONE_IN_OUT_STOCK(pData As String)
   mNoneInOutStock = pData
End Property

Public Property Get P_NONE_IN_OUT_STOCK() As String
   P_NONE_IN_OUT_STOCK = mNoneInOutStock
End Property

Public Property Let P_INV_REMARK(pData As String)
   mInvRemark = pData
End Property

Public Property Get P_INV_REMARK() As String
   P_INV_REMARK = mInvRemark
End Property

Public Property Let P_INV_STATUS(pData As String)
   mInvRemark = pData
End Property

Public Property Get P_INV_STATUS() As String
   P_INV_STATUS = mInvStatus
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

'--------------------------------------------------------------------------------------

Public Property Get P_OFFICE_MAT_ID() As String
   P_OFFICE_MAT_ID = mOfficeMatID
End Property

Public Property Let P_OFFICE_MAT_ID(value As String)
   mOfficeMatID = value
End Property

Public Property Get P_OFFICE_MAT_CODE() As String
   P_OFFICE_MAT_CODE = mOfficeMatCode
End Property

Public Property Let P_OFFICE_MAT_CODE(value As String)
   mOfficeMatCode = value
End Property

Public Property Get P_OFFICE_MAT_NAME() As String
   P_OFFICE_MAT_NAME = mOfficeMatName
End Property

Public Property Let P_OFFICE_MAT_NAME(value As String)
   mOfficeMatName = value
End Property

Public Property Get P_OFFICE_MAT_TYPE_ID() As String
   P_OFFICE_MAT_TYPE_ID = mOfficeMatTypeID
End Property

Public Property Let P_OFFICE_MAT_TYPE_ID(value As String)
   mOfficeMatTypeID = value
End Property

Public Property Get P_OFFICE_MAT_TYPE_CODE() As String
   P_OFFICE_MAT_TYPE_CODE = mOfficeMatTypeCode
End Property

Public Property Let P_OFFICE_MAT_TYPE_CODE(value As String)
   mOfficeMatTypeCode = value
End Property

Public Property Get P_OFFICE_MAT_TYPE_NAME() As String
   P_OFFICE_MAT_TYPE_NAME = mOfficeMatTypeName
End Property

Public Property Let P_OFFICE_MAT_TYPE_NAME(value As String)
   mOfficeMatTypeName = value
End Property

Public Property Get P_UNIT_ID() As String
   P_UNIT_ID = mUnitID
End Property

Public Property Let P_UNIT_ID(value As String)
   mUnitID = value
End Property

Public Property Get P_UNIT_CODE() As String
   P_UNIT_CODE = mUnitCode
End Property

Public Property Let P_UNIT_CODE(value As String)
   mUnitCode = value
End Property

Public Property Get P_UNIT_SHORT_NAME() As String
   P_UNIT_SHORT_NAME = mUnitShortName
End Property

Public Property Let P_UNIT_SHORT_NAME(value As String)
   mUnitShortName = value
End Property

Public Property Get P_UNIT_NAME() As String
   P_UNIT_NAME = mUnitName
End Property

Public Property Let P_UNIT_NAME(value As String)
   mUnitName = value
End Property

Public Property Get P_OFFICE_MAT_MAKE_ID() As String
   P_OFFICE_MAT_MAKE_ID = mOfficeMatMakeID
End Property

Public Property Let P_OFFICE_MAT_MAKE_ID(value As String)
   mOfficeMatMakeID = value
End Property

Public Property Get P_OFFICE_MAT_MAKE_CODE() As String
   P_OFFICE_MAT_MAKE_CODE = mOfficeMatMakeCode
End Property

Public Property Let P_OFFICE_MAT_MAKE_CODE(value As String)
   mOfficeMatMakeCode = value
End Property

Public Property Get P_OFFICE_MAT_MAKE_NAME() As String
   P_OFFICE_MAT_MAKE_NAME = mOfficeMatMakeName
End Property

Public Property Let P_OFFICE_MAT_MAKE_NAME(value As String)
   mOfficeMatMakeName = value
End Property

Public Property Get P_OFFICE_MAT_SIZE() As String
   P_OFFICE_MAT_SIZE = mOfficeMatSize
End Property

Public Property Let P_OFFICE_MAT_SIZE(value As String)
   mOfficeMatSize = value
End Property

Public Property Get P_LOWER_LIMIT() As String
   P_LOWER_LIMIT = mLowerLimit
End Property

Public Property Let P_LOWER_LIMIT(value As String)
   mLowerLimit = value
End Property

Public Property Get P_UPPER_LIMIT() As String
   P_UPPER_LIMIT = mUpperLimit
End Property

Public Property Let P_UPPER_LIMIT(value As String)
   mUpperLimit = value
End Property

Public Property Get P_REMARK() As String
   P_REMARK = mRemark
End Property

Public Property Let P_REMARK(value As String)
   mRemark = value
End Property

Public Property Get P_STATUS() As String
   P_STATUS = mStatus
End Property

Public Property Let P_STATUS(value As String)
   mStatus = value
End Property

Public Property Get P_STATUS_DESC() As String
   P_STATUS_DESC = GetCondition(mStatus, "Y", "N", "ใช้งาน", "ยกเลิก")
End Property
