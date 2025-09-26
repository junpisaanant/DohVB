VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsOrg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private sORG_FULLCODE As String
Private sORG_TASK_NAME As String
Private sORG_NAME As String
Private sORG_ID As String
Private sORG_CENTER As String
Private sORG_TASK As String
Private sORG_LEVEL As String
Private sADDR_NO As String
Private sADDR_MOO As String
Private sADDR_BUILDING As String
Private sADDR_ROAD As String
Private sADDR_TUMBON As String
Private sADDR_AMPHUR As String
Private sADDR_FULL As String
Private sADDR_SHORT As String
Private sPRV_NAME As String
Private sPRV_CODE As String
Private sADDR_POSTCODE As String
Private sTEL As String
Private sFAX As String
Private sFINANCE_PLACE As String
Private sAREA_CODE As String
Private sFUND_CODE As String
Private sFUND_ORG_CODE As String
Private sFUND_ACC_CODE As String
Private sOrgAddr As OrgAddressType

Public Property Get ADDR_FULL() As String
   ADDR_FULL = Format_Address(sOrgAddr, FUll_ADDR)
End Property
Public Property Get ADDR_SHORT() As String
   ADDR_SHORT = Format_Address(sOrgAddr, SHORT_ADDR)
End Property

Public Property Get isORG_CENTER() As Boolean
   If sORG_CENTER = "Y" Then
      isORG_CENTER = True
   Else
      isORG_CENTER = False
   End If
End Property

Public Property Get ORG_FULLCODE() As String
   ORG_FULLCODE = sORG_FULLCODE
End Property

Public Property Get ORG_TASK_NAME() As String
   ORG_TASK_NAME = sORG_TASK_NAME
End Property
Public Property Get ORG_NAME() As String
   ORG_NAME = sORG_NAME
End Property
Public Property Get ORG_ID() As String
   ORG_ID = sORG_ID
End Property
Public Property Get ORG_CENTER() As String
   ORG_CENTER = sORG_CENTER
End Property
Public Property Get ORG_TASK() As String
   ORG_TASK = sORG_TASK
End Property
Public Property Get ORG_LEVEL() As String
   ORG_LEVEL = sORG_LEVEL
End Property
Public Property Get ADDR_NO() As String
   ADDR_NO = sADDR_NO
    
End Property
Public Property Get ADDR_MOO() As String
   ADDR_MOO = sADDR_MOO
End Property
Public Property Get ADDR_BUILDING() As String
   ADDR_BUILDING = sADDR_BUILDING
End Property
Public Property Get ADDR_ROAD() As String
   ADDR_ROAD = sADDR_ROAD
End Property
Public Property Get ADDR_TUMBON() As String
   ADDR_ROAD = sADDR_ROAD
End Property
Public Property Get ADDR_AMPHUR() As String
   ADDR_AMPHUR = sADDR_AMPHUR
End Property
Public Property Get PRV_CODE() As String
   PRV_CODE = sPRV_CODE
End Property
Public Property Get PRV_NAME() As String
   PRV_NAME = sPRV_NAME
End Property
Public Property Get ADDR_POSTCODE() As String
   ADDR_POSTCODE = sADDR_POSTCODE
End Property
Public Property Get TEL() As String
   TEL = sTEL
End Property
Public Property Get FAX() As String
   FAX = sFAX
End Property
Public Property Get FINANCE_PLACE() As String
   FINANCE_PLACE = sFINANCE_PLACE
End Property
Public Property Get AREA_CODE() As String
   FINANCE_PLACE = sFINANCE_PLACE
End Property
Public Property Get FUND_CODE() As String
   FUND_CODE = sFUND_CODE
End Property
Public Property Get FUND_ORG_CODE() As String
   FUND_ORG_CODE = sFUND_ORG_CODE
End Property
Public Property Get FUND_ACC_CODE() As String
   FUND_ACC_CODE = sFUND_ACC_CODE
End Property
Public Property Let ORG_FULLCODE(ByVal val As String)
   sORG_FULLCODE = val
End Property
Public Property Let ORG_TASK_NAME(ByVal val As String)
sORG_TASK_NAME = val
End Property
Public Property Let ORG_NAME(ByVal val As String)
sORG_NAME = val
End Property
Public Property Let ORG_ID(ByVal val As String)
sORG_ID = val
End Property
Public Property Let ORG_CENTER(ByVal val As String)
sORG_CENTER = val
End Property
Public Property Let ORG_TASK(ByVal val As String)
sORG_TASK = val
End Property
Public Property Let ORG_LEVEL(ByVal val As String)
sORG_LEVEL = val
End Property
Public Property Let ADDR_NO(ByVal val As String)
sADDR_NO = val
sOrgAddr.addrNo = val
End Property
Public Property Let ADDR_MOO(ByVal val As String)
sADDR_MOO = val
sOrgAddr.addrMoo = val
End Property
Public Property Let ADDR_BUILDING(ByVal val As String)
sADDR_BUILDING = val
sOrgAddr.addrBuilding = val
End Property
Public Property Let ADDR_ROAD(ByVal val As String)
sADDR_ROAD = val
sOrgAddr.addrRoad = val
End Property
Public Property Let ADDR_TUMBON(ByVal val As String)
sADDR_TUMBON = val
sOrgAddr.addrTumbon = val
End Property
Public Property Let ADDR_AMPHUR(ByVal val As String)
sADDR_AMPHUR = val
sOrgAddr.addrAmphur = val
End Property
Public Property Let PRV_CODE(ByVal val As String)
sPRV_CODE = val
sOrgAddr.addrPrvCode = val
End Property
Public Property Let PRV_NAME(ByVal val As String)
sPRV_NAME = val
sOrgAddr.addrPrvName = val
End Property
Public Property Let ADDR_POSTCODE(ByVal val As String)
sADDR_POSTCODE = val
sOrgAddr.addrPostCode = val
End Property
Public Property Let TEL(ByVal val As String)
sTEL = val
End Property
Public Property Let FAX(ByVal val As String)
sFAX = val
End Property
Public Property Let FINANCE_PLACE(ByVal val As String)
sFINANCE_PLACE = val
End Property
Public Property Let AREA_CODE(ByVal val As String)
sAREA_CODE = val

End Property
Public Property Let FUND_CODE(ByVal val As String)
sFUND_CODE = val
End Property
Public Property Let FUND_ORG_CODE(ByVal val As String)
sFUND_ORG_CODE = val
End Property
Public Property Let FUND_ACC_CODE(ByVal val As String)
sFUND_ACC_CODE = val
End Property
