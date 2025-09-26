VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsDisposal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "Disposal"

Private sNOTE_AT As String
Private sNOTE_DATE As String
Private sNOTE_DAY As String
Private sNOTE_MONTH As String
Private sNOTE_YEAR As String
Private sBIDER_NAME As String
Private sBIDER_NO As String
Private sBIDER_MOO As String
Private sBIDER_ROAD As String
Private sBIDER_TUMBON As String
Private sBIDER_AMPHUR As String
Private sBIDER_PROVINCE As String
Private sBIDER_CARD_ID As String
Private sAMT1 As String
Private sAMT1_TH As String
Private sAMT2_TH As String
Private sAMT2 As String
Private sAMT3 As String
Private sAMT3_TH As String
Private sAMT_ASS As String
Private sAMT_ASS_TH As String
Private sANN_ERN_AMT As String
Private sANN_ERN_AMT_TH As String
Private sCOMMITTE1 As String
Private sCOMMITTE2 As String
Private sCOMMITTE3 As String
Private sBIDER_CARD_ID_DATE As String
Private sBIDER_CARD_ID_EX_DATE As String
Private sPERCENT As String
Private sCOMMITTEE_SALES1 As String
Private sCOMMITTEE_SALES2 As String
Private sCOMMITTEE_SALES3 As String

Public Property Get COMMITTEE_SALES1() As String
   COMMITTEE_SALES1 = sCOMMITTEE_SALES1
End Property
Public Property Let COMMITTEE_SALES1(value As String)
   sCOMMITTEE_SALES1 = value
End Property
Public Property Get COMMITTEE_SALES2() As String
   COMMITTEE_SALES2 = sCOMMITTEE_SALES2
End Property
Public Property Let COMMITTEE_SALES2(value As String)
   sCOMMITTEE_SALES2 = value
End Property
Public Property Get COMMITTEE_SALES3() As String
   COMMITTEE_SALES3 = sCOMMITTEE_SALES3
End Property
Public Property Let COMMITTEE_SALES3(value As String)
   sCOMMITTEE_SALES3 = value
End Property
Public Property Get PERCENT() As String
   PERCENT = sPERCENT
End Property
Public Property Let PERCENT(value As String)
   sPERCENT = value
End Property

Public Property Get BIDER_CARD_ID_DATE() As String
   BIDER_CARD_ID_DATE = sBIDER_CARD_ID_DATE
End Property
Public Property Let BIDER_CARD_ID_DATE(value As String)
   sBIDER_CARD_ID_DATE = value
End Property
Public Property Get BIDER_CARD_ID_EX_DATE() As String
   BIDER_CARD_ID_EX_DATE = sBIDER_CARD_ID_EX_DATE
End Property
Public Property Let BIDER_CARD_ID_EX_DATE(value As String)
   sBIDER_CARD_ID_EX_DATE = value
End Property
Public Property Get COMMITTE3() As String
   COMMITTE3 = sCOMMITTE3
End Property
Public Property Let COMMITTE3(value As String)
   sCOMMITTE3 = value
End Property
Public Property Get COMMITTE2() As String
   COMMITTE2 = sCOMMITTE2
End Property
Public Property Let COMMITTE2(value As String)
   sCOMMITTE2 = value
End Property
Public Property Get COMMITTE1() As String
   COMMITTE1 = sCOMMITTE1
End Property
Public Property Let COMMITTE1(value As String)
   sCOMMITTE1 = value
End Property
Public Property Get AMT_ASS_TH() As String
   AMT_ASS_TH = sAMT_ASS_TH
End Property
Public Property Let AMT_ASS_TH(value As String)
   sAMT_ASS_TH = value
End Property
Public Property Get AMT_ASS() As String
   AMT_ASS = sAMT_ASS
End Property
Public Property Let AMT_ASS(value As String)
   sAMT_ASS = value
End Property
Public Property Get AMT3_TH() As String
   AMT3_TH = sAMT3_TH
End Property
Public Property Let AMT3_TH(value As String)
   sAMT3_TH = value
End Property
Public Property Get AMT3() As String
   AMT3 = sAMT3
End Property
Public Property Let AMT3(value As String)
   sAMT3 = value
End Property
Public Property Get AMT2() As String
   AMT2 = sAMT2
End Property
Public Property Let AMT2(value As String)
   sAMT2 = value
End Property
Public Property Get AMT2_TH() As String
   AMT2_TH = sAMT2_TH
End Property
Public Property Let AMT2_TH(value As String)
   sAMT2_TH = value
End Property
Public Property Get AMT1_TH() As String
   AMT1_TH = sAMT1_TH
End Property
Public Property Let AMT1_TH(value As String)
   sAMT1_TH = value
End Property
Public Property Get AMT1() As String
   AMT1 = sAMT1
End Property
Public Property Let AMT1(value As String)
   sAMT1 = value
End Property

Public Property Get ANN_ERN_AMT() As String
   ANN_ERN_AMT = sANN_ERN_AMT
End Property
Public Property Let ANN_ERN_AMT(value As String)
   sANN_ERN_AMT = value
End Property
Public Property Get ANN_ERN_AMT_TH() As String
   ANN_ERN_AMT_TH = sANN_ERN_AMT_TH
End Property
Public Property Let ANN_ERN_AMT_TH(value As String)
   sANN_ERN_AMT_TH = value
End Property

Public Property Get BIDER_CARD_ID() As String
   BIDER_CARD_ID = sBIDER_CARD_ID
End Property
Public Property Let BIDER_CARD_ID(value As String)
   sBIDER_CARD_ID = value
End Property
Public Property Get BIDER_PROVINCE() As String
   BIDER_PROVINCE = sBIDER_PROVINCE
End Property
Public Property Let BIDER_PROVINCE(value As String)
   sBIDER_PROVINCE = value
End Property
Public Property Get BIDER_AMPHUR() As String
   BIDER_AMPHUR = sBIDER_AMPHUR
End Property
Public Property Let BIDER_AMPHUR(value As String)
   sBIDER_AMPHUR = value
End Property
Public Property Get BIDER_TUMBON() As String
   BIDER_TUMBON = sBIDER_TUMBON
End Property
Public Property Let BIDER_TUMBON(value As String)
   sBIDER_TUMBON = value
End Property
Public Property Get BIDER_ROAD() As String
   BIDER_ROAD = sBIDER_ROAD
End Property
Public Property Let BIDER_ROAD(value As String)
   sBIDER_ROAD = value
End Property
Public Property Get BIDER_MOO() As String
   BIDER_MOO = sBIDER_MOO
End Property
Public Property Let BIDER_MOO(value As String)
   sBIDER_MOO = value
End Property
Public Property Get BIDER_NO() As String
   BIDER_NO = sBIDER_NO
End Property
Public Property Let BIDER_NO(value As String)
   sBIDER_NO = value
End Property
Public Property Get BIDER_NAME() As String
   BIDER_NAME = sBIDER_NAME
End Property
Public Property Let BIDER_NAME(value As String)
   sBIDER_NAME = value
End Property
Public Property Get NOTE_YEAR() As String
   NOTE_YEAR = sNOTE_YEAR
End Property
Public Property Let NOTE_YEAR(value As String)
   sNOTE_YEAR = value
End Property
Public Property Get NOTE_MONTH() As String
   NOTE_MONTH = sNOTE_MONTH
End Property
Public Property Let NOTE_MONTH(value As String)
   sNOTE_MONTH = value
End Property
Public Property Get NOTE_DAY() As String
   NOTE_DAY = sNOTE_DAY
End Property
Public Property Let NOTE_DAY(value As String)
   sNOTE_DAY = value
End Property
Public Property Get NOTE_DATE() As String
   NOTE_DATE = sNOTE_DATE
End Property
Public Property Let NOTE_DATE(value As String)
   sNOTE_DATE = value
End Property
Public Property Get NOTE_AT() As String
   NOTE_AT = sNOTE_AT
End Property
Public Property Let NOTE_AT(value As String)
   sNOTE_AT = value
End Property
