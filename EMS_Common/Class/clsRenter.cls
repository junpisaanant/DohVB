VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRenter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRenter"

Private mRenterID As String
Private mRenterType As String
Private mRenterCode As String
Private mRenterName As String
Private mRenterTitleName As String
Private mRenterFirstName As String
Private mRenterLastName As String
Private mRenterTaxID As String
Private mRenterAddr As String
Private mRenterTel As String
Private mRenterFax As String
Private mRenterCardID As String
Private mStatus As String
Private mRenterDohOrder As String


Public Property Get gRenterTaxId() As String
   gRenterTaxId = mRenterTaxID
End Property
Public Property Let sRenterTaxId(val As String)
   mRenterTaxID = val
End Property

Public Property Get gRenterAddr() As String
   gRenterAddr = mRenterAddr
End Property
Public Property Let sRenterAddr(val As String)
   mRenterAddr = val
End Property

Public Property Get gRenterTel() As String
   gRenterTel = mRenterTel
End Property
Public Property Let sRenterTel(val As String)
   mRenterTel = val
End Property

Public Property Get gRenterFax() As String
   gRenterFax = mRenterFax
End Property
Public Property Let sRenterFax(val As String)
   mRenterFax = val
End Property





Public Property Get gRenterID() As String
   gRenterID = mRenterID
End Property
Public Property Let sRenterID(sRenterID)
 mRenterID = sRenterID
End Property

Public Property Get gRenterName() As String
   gRenterName = mRenterName
End Property
Public Property Let sRenterName(val As String)
   mRenterName = val
End Property
Public Property Get gRenterType() As String
   gRenterType = mRenterType
End Property
Public Property Let sRenterType(sRenterType)
   mRenterType = sRenterType
End Property

Public Property Get gRenterCode() As String
   gRenterCode = mRenterCode
End Property
Public Property Let sRenterCode(sRenterCode As String)
   mRenterCode = sRenterCode
End Property

Public Property Get gRenterTitleName() As String
   gRenterTitleName = mRenterTitleName
End Property
Public Property Let sRenterTitleName(sRenterTitleName As String)
   mRenterTitleName = sRenterTitleName
End Property

Public Property Get gRenterFirstName() As String
   gRenterFirstName = mRenterFirstName
End Property
Public Property Let sRenterFirstName(sRenterFirstName As String)
   mRenterFirstName = sRenterFirstName
End Property

Public Property Get gRenterLastName() As String
   gRenterLastName = mRenterLastName
End Property
Public Property Let sRenterLastName(sRenterLastName As String)
   mRenterLastName = sRenterLastName
End Property


Public Property Get gRenterCardID() As String
   gRenterCardID = mRenterCardID
End Property
Public Property Let sRenterCardID(sRenterCardID As String)
   mRenterCardID = sRenterCardID
End Property

Public Property Get gStatus() As String
   gStatus = mStatus
End Property
Public Property Let sStatus(sStatus As String)
   mStatus = sStatus
End Property

Public Property Get gRenterDohOrder() As String
   gRenterDohOrder = mRenterDohOrder
End Property
Public Property Let sRenterDohOrder(sRenterDohOrder As String)
   mRenterDohOrder = sRenterDohOrder
End Property
