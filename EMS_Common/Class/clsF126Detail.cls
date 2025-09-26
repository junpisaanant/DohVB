VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF126Detail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "F126Detail"
 
Private item_count As Long
Private unit As String
Private make_code As String
Private doh_code As String
Private detail As String
Private amount As String
Private mMakeName As String
Private mGroupName As String
Private mLicenseNum As String
Private mEngineNum As String
Private mChassisNum As String
Private mRemark As String


Public Property Get Remark() As String
   Remark = mRemark
End Property
Public Property Let Remark(value As String)
   mRemark = value
End Property
Public Property Get ChassisNum() As String
   ChassisNum = mChassisNum
End Property
Public Property Let ChassisNum(value As String)
   mChassisNum = value
End Property
Public Property Get EngineNum() As String
   EngineNum = mEngineNum
End Property
Public Property Let EngineNum(value As String)
   mEngineNum = value
End Property

Public Property Get LicenseNum() As String
   LicenseNum = mLicenseNum
End Property
Public Property Let LicenseNum(value As String)
   mLicenseNum = value
End Property

Public Property Get GroupName() As String
   GroupName = mGroupName
End Property
Public Property Let GroupName(value As String)
   mGroupName = value
End Property

Public Property Get MakeName() As String
   MakeName = mMakeName
End Property
Public Property Let MakeName(value As String)
   mMakeName = value
End Property


Public Property Get getAmount() As String
   getAmount = amount
End Property
Public Property Let setAmount(value As String)
   amount = value
End Property

Public Property Get getDetail() As String
   getDetail = detail
End Property
Public Property Let setDetail(value As String)
   detail = value
End Property

Public Property Get getDOHCode() As String
   getDOHCode = doh_code
End Property
Public Property Let setDOHCode(value As String)
   doh_code = value
End Property

Public Property Get getMakeCode() As String
   getMakeCode = make_code
End Property
Public Property Let setMakeCode(value As String)
   make_code = value
End Property

Public Property Get getItemCount() As Long
   getItemCount = item_count
End Property
Public Property Let setItemCount(value As Long)
   item_count = value
End Property

Public Property Get getUnit() As String
   getUnit = unit
End Property
Public Property Let setUnit(value As String)
   unit = value
End Property
