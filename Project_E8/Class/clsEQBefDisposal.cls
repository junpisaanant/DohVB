VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsEQBefDisposal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "EQBefDisposal"
Private sNOTE_INFORM As String
Private sNOTE_APPR_DESC As String
Private sNOTE_APPR_DATE As String
Private sNOTE_APPR_PROC_DESC As String
Private sNOTE_APPR_PROC_AMT As String
Private sNOTE_COST_AMT As String
Private sNOTE_BIDDER_NAME As String
Private sNOTE_BIDDER_NO As String
Private sNOTE_BIDDER_MOO As String
Private sNOTE_BIDDER_ROAD As String
Private sNOTE_BIDDER_TUMBON As String
Private sNOTE_BIDDER_AMPHUR As String
Private sNOTE_BIDDER_PROVINCE As String
Private sNOTE_BIDDER_PRICE As String
Private sNOTE_BIDDER_PRICE_TH As String
Private sNOTE_COST_AMT_TH As String
Private sNOTE_COST_DIFF As String
Private sNOTE_COST_STATE As String
Private sSIGN_NAME As String
Private sSIGN_POS As String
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

Public Property Get NOTE_BIDDER_PRICE_TH() As String
   NOTE_BIDDER_PRICE_TH = sNOTE_BIDDER_PRICE_TH
End Property
Public Property Let NOTE_BIDDER_PRICE_TH(value As String)
   sNOTE_BIDDER_PRICE_TH = value
End Property

Public Property Get NOTE_COST_AMT_TH() As String
   NOTE_COST_AMT_TH = sNOTE_COST_AMT_TH
End Property
Public Property Let NOTE_COST_AMT_TH(value As String)
   sNOTE_COST_AMT_TH = value
End Property

Public Property Get NOTE_COST_DIFF() As String
   NOTE_COST_DIFF = sNOTE_COST_DIFF
End Property
Public Property Let NOTE_COST_DIFF(value As String)
   sNOTE_COST_DIFF = value
End Property

Public Property Get NOTE_COST_STATE() As String
   NOTE_COST_STATE = sNOTE_COST_STATE
End Property
Public Property Let NOTE_COST_STATE(value As String)
   sNOTE_COST_STATE = value
End Property

Public Property Get NOTE_INFORM() As String
   NOTE_INFORM = sNOTE_INFORM
End Property
Public Property Let NOTE_INFORM(value As String)
   sNOTE_INFORM = value
End Property

Public Property Get NOTE_APPR_DESC() As String
   NOTE_APPR_DESC = sNOTE_APPR_DESC
End Property
Public Property Let NOTE_APPR_DESC(value As String)
   sNOTE_APPR_DESC = value
End Property

Public Property Get NOTE_APPR_DATE() As String
   NOTE_APPR_DATE = sNOTE_APPR_DATE
End Property
Public Property Let NOTE_APPR_DATE(value As String)
   sNOTE_APPR_DATE = value
End Property

Public Property Get NOTE_APPR_PROC_DESC() As String
   NOTE_APPR_PROC_DESC = sNOTE_APPR_PROC_DESC
End Property
Public Property Let NOTE_APPR_PROC_DESC(value As String)
   sNOTE_APPR_PROC_DESC = value
End Property

Public Property Get NOTE_APPR_PROC_AMT() As String
   NOTE_APPR_PROC_AMT = sNOTE_APPR_PROC_AMT
End Property
Public Property Let NOTE_APPR_PROC_AMT(value As String)
   sNOTE_APPR_PROC_AMT = value
End Property

Public Property Get NOTE_COST_AMT() As String
   NOTE_COST_AMT = sNOTE_COST_AMT
End Property
Public Property Let NOTE_COST_AMT(value As String)
   sNOTE_COST_AMT = value
End Property

Public Property Get NOTE_BIDDER_NAME() As String
   NOTE_BIDDER_NAME = sNOTE_BIDDER_NAME
End Property
Public Property Let NOTE_BIDDER_NAME(value As String)
   sNOTE_BIDDER_NAME = value
End Property

Public Property Get NOTE_BIDDER_NO() As String
   NOTE_BIDDER_NO = sNOTE_BIDDER_NO
End Property
Public Property Let NOTE_BIDDER_NO(value As String)
   sNOTE_BIDDER_NO = value
End Property

Public Property Get NOTE_BIDDER_MOO() As String
   NOTE_BIDDER_MOO = sNOTE_BIDDER_MOO
End Property
Public Property Let NOTE_BIDDER_MOO(value As String)
   sNOTE_BIDDER_MOO = value
End Property

Public Property Get NOTE_BIDDER_ROAD() As String
   NOTE_BIDDER_ROAD = sNOTE_BIDDER_ROAD
End Property
Public Property Let NOTE_BIDDER_ROAD(value As String)
   sNOTE_BIDDER_ROAD = value
End Property

Public Property Get NOTE_BIDDER_TUMBON() As String
   NOTE_BIDDER_TUMBON = sNOTE_BIDDER_TUMBON
End Property
Public Property Let NOTE_BIDDER_TUMBON(value As String)
   sNOTE_BIDDER_TUMBON = value
End Property

Public Property Get NOTE_BIDDER_AMPHUR() As String
   NOTE_BIDDER_AMPHUR = sNOTE_BIDDER_AMPHUR
End Property
Public Property Let NOTE_BIDDER_AMPHUR(value As String)
   sNOTE_BIDDER_AMPHUR = value
End Property

Public Property Get NOTE_BIDDER_PROVINCE() As String
   NOTE_BIDDER_PROVINCE = sNOTE_BIDDER_PROVINCE
End Property
Public Property Let NOTE_BIDDER_PROVINCE(value As String)
   sNOTE_BIDDER_PROVINCE = value
End Property

Public Property Get NOTE_BIDDER_PRICE() As String
   NOTE_BIDDER_PRICE = sNOTE_BIDDER_PRICE
End Property
Public Property Let NOTE_BIDDER_PRICE(value As String)
   sNOTE_BIDDER_PRICE = value
End Property
