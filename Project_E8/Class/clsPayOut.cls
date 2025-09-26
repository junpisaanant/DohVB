VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPayOut"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "PayOut"

Private sInform As String
Private sDocNo As String
Private sSellObject As String
Private sAmt As String
Private sAmtTh As String
Private sOrgName As String
Private sInGovTimeBy As String
Private sDocDate As String
Private sDocDay As String
Private sDocMonth As String
Private sDocYear As String
Private sBidDate As String
Private sBidDay As String
Private sBidMonth As String
Private sBidYear As String
Private sBidTime As String
Private sBidPlace As String
Private sSIGN_NAME As String
Private sSIGN_POS As String
Private sANN_REMARK As String
Private sAnnType As String

Public Property Get ANN_REMARK() As String
   ANN_REMARK = sANN_REMARK
End Property
Public Property Let ANN_REMARK(value As String)
   sANN_REMARK = value
End Property

Public Property Get AnnType() As String
   AnnType = sAnnType
End Property
Public Property Let AnnType(value As String)
   sAnnType = value
End Property

Public Property Get BidDay() As String
   BidDay = sBidDay
End Property
Public Property Let BidDay(value As String)
   sBidDay = value
End Property

Public Property Get BidMonth() As String
   BidMonth = sBidMonth
End Property
Public Property Let BidMonth(value As String)
   sBidMonth = value
End Property

Public Property Get BidYear() As String
   BidYear = sBidYear
End Property
Public Property Let BidYear(value As String)
   sBidYear = value
End Property

Public Property Get SIGN_POS() As String
   SIGN_POS = sSIGN_POS
End Property
Public Property Let SIGN_POS(value As String)
   sSIGN_POS = value
End Property

Public Property Get SIGN_NAME() As String
   SIGN_NAME = sSIGN_NAME
End Property
Public Property Let SIGN_NAME(value As String)
   sSIGN_NAME = value
End Property

Public Property Get BidTime() As String
   BidTime = sBidTime
End Property
Public Property Let BidTime(value As String)
   sBidTime = value
End Property

Public Property Get Inform() As String
   Inform = sInform
End Property
Public Property Let Inform(value As String)
   sInform = value
End Property

Public Property Get DocNo() As String
   DocNo = sDocNo
End Property
Public Property Let DocNo(value As String)
   sDocNo = value
End Property

Public Property Get SellObject() As String
   SellObject = sSellObject
End Property
Public Property Let SellObject(value As String)
   sSellObject = value
End Property

Public Property Get Amt() As String
   Amt = sAmt
End Property
Public Property Let Amt(value As String)
   sAmt = value
End Property

Public Property Get AmtTh() As String
   AmtTh = sAmtTh
End Property
Public Property Let AmtTh(value As String)
   sAmtTh = value
End Property

Public Property Get OrgName() As String
   OrgName = sOrgName
End Property
Public Property Let OrgName(value As String)
   sOrgName = value
End Property

Public Property Get InGovTimeBy() As String
   InGovTimeBy = sInGovTimeBy
End Property
Public Property Let InGovTimeBy(value As String)
   sInGovTimeBy = value
End Property

Public Property Get BidDate() As String
   BidDate = sBidDate
End Property
Public Property Let BidDate(value As String)
   sBidDate = value
End Property

Public Property Get BidPlace() As String
   BidPlace = sBidPlace
End Property
Public Property Let BidPlace(value As String)
   sBidPlace = value
End Property
'#######################################
Public Property Get DocDate() As String
   DocDate = sDocDate
End Property
Public Property Let DocDate(value As String)
   sDocDate = value
End Property

Public Property Get DocDay() As String
   DocDay = sDocDay
End Property
Public Property Let DocDay(value As String)
   sDocDay = value
End Property

Public Property Get DocMonth() As String
   DocMonth = sDocMonth
End Property
Public Property Let DocMonth(value As String)
   sDocMonth = value
End Property

Public Property Get DocYear() As String
   DocYear = sDocYear
End Property
Public Property Let DocYear(value As String)
   sDocYear = value
End Property

