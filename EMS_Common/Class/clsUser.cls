VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_sUserID As String
Private m_sUserName As String
Private m_sFirstName As String
Private m_sLastName As String
Private m_Org_ID As String
Private m_Org_Code As String
Private m_Org_SubCode As String
Private m_Org_Name As String
Private m_Org_Level As String
Private m_Org_Center As String
Private m_Org_Task As String
Private m_Org_ADDR_NO As String
Private m_Org_ADDR_MOO As String
Private m_Org_ADDR_BUILDING As String
Private m_Org_ADDR_ROAD As String
Private m_Org_ADDR_TUMBON As String
Private m_Org_ADDR_AMPHUR As String
Private m_Org_ADDR_POSTCODE As String
Private m_Org_FULL_ADDR As String
Private m_Org_SHORT_ADDR As String
Private m_PRV_CODE As String
Private m_PRV_NAME As String
Private m_Org_Tel As String
Private m_Parent_Org_ID As String
Private m_Parent_Org_Code As String
Private m_Parent_Org_SubCode As String
Private m_Parent_Org_Name As String
Private m_Default_Budget_Year As String

Public Property Get Default_Budget_Year() As String
   Default_Budget_Year = m_Default_Budget_Year
End Property

Public Property Let Default_Budget_Year(ByVal sValue As String)
   m_Default_Budget_Year = sValue
End Property

Public Property Get ORG_FULLCODE() As String
   ORG_FULLCODE = m_Org_Code & m_Org_SubCode
End Property
Public Property Get Org_FullName() As String
   Org_FullName = m_Org_Code & "-" & m_Org_SubCode & " " & m_Org_Name & " " & m_Parent_Org_Name
End Property

Public Property Get Parent_Org_Name() As String
   Parent_Org_Name = m_Parent_Org_Name
End Property

Public Property Let Parent_Org_Name(ByVal sValue As String)
   m_Parent_Org_Name = sValue
End Property

Public Property Get Parent_Org_SubCode() As String
   Parent_Org_SubCode = m_Parent_Org_SubCode
End Property

Public Property Let Parent_Org_SubCode(ByVal sValue As String)
   m_Parent_Org_SubCode = sValue
End Property

Public Property Get Parent_Org_Code() As String
   Parent_Org_Code = m_Parent_Org_Code
End Property

Public Property Let Parent_Org_Code(ByVal sValue As String)
   m_Parent_Org_Code = sValue
End Property

Public Property Get Parent_Org_ID() As String
   Parent_Org_ID = m_Parent_Org_ID
End Property

Public Property Let Parent_Org_ID(ByVal sValue As String)
   m_Parent_Org_ID = sValue
End Property

Public Property Get ORG_TASK() As String
   ORG_TASK = m_Org_Task
End Property

Public Property Let ORG_TASK(ByVal sValue As String)
   m_Org_Task = sValue
End Property

Public Property Get Org_Center() As String
   Org_Center = m_Org_Center
End Property

Public Property Let Org_Center(ByVal sValue As String)
   m_Org_Center = sValue
End Property

Public Property Get Org_Level() As String
   Org_Level = m_Org_Level
End Property

Public Property Let Org_Level(ByVal sValue As String)
   m_Org_Level = sValue
End Property

Public Property Get Parent_Org_Tel() As String
   Parent_Org_Tel = m_Org_Tel
End Property

Public Property Let Org_Tel(ByVal sValue As String)
   m_Org_Tel = sValue
End Property

Public Property Get Org_ADDR_NO() As String
   Org_ADDR_NO = m_Org_ADDR_NO
End Property

Public Property Let Org_ADDR_NO(ByVal sValue As String)
   m_Org_ADDR_NO = sValue
End Property

Public Property Get Org_ADDR_MOO() As String
   Org_ADDR_MOO = m_Org_ADDR_MOO
End Property

Public Property Let Org_ADDR_MOO(ByVal sValue As String)
   m_Org_ADDR_MOO = sValue
End Property

Public Property Get Org_ADDR_BUILDING() As String
   Org_ADDR_BUILDING = m_Org_ADDR_BUILDING
End Property

Public Property Let Org_ADDR_BUILDING(ByVal sValue As String)
   m_Org_ADDR_BUILDING = sValue
End Property

Public Property Get Org_ADDR_ROAD() As String
   Org_ADDR_ROAD = m_Org_ADDR_ROAD
End Property

Public Property Let Org_ADDR_ROAD(ByVal sValue As String)
   m_Org_ADDR_ROAD = sValue
End Property

Public Property Get Org_ADDR_TUMBON() As String
   Org_ADDR_TUMBON = m_Org_ADDR_TUMBON
End Property

Public Property Let Org_ADDR_TUMBON(ByVal sValue As String)
   m_Org_ADDR_TUMBON = sValue
End Property

Public Property Get Org_ADDR_AMPHUR() As String
   Org_ADDR_AMPHUR = m_Org_ADDR_AMPHUR
End Property

Public Property Let Org_ADDR_AMPHUR(ByVal sValue As String)
   m_Org_ADDR_AMPHUR = sValue
End Property

Public Property Get Org_ADDR_POSTCODE() As String
   Org_ADDR_POSTCODE = m_Org_ADDR_POSTCODE
End Property

Public Property Let Org_ADDR_POSTCODE(ByVal sValue As String)
   m_Org_ADDR_POSTCODE = sValue
End Property

Public Property Get Org_Name() As String
   Org_Name = m_Org_Name
End Property

Public Property Let Org_Name(ByVal sValue As String)
   m_Org_Name = sValue
End Property

Public Property Get Org_SubCode() As String
   Org_SubCode = m_Org_SubCode
End Property

Public Property Let Org_SubCode(ByVal sValue As String)
   m_Org_SubCode = sValue
End Property

Public Property Get Org_Code() As String
   Org_Code = m_Org_Code
End Property

Public Property Let Org_Code(ByVal sValue As String)
   m_Org_Code = sValue
End Property

Public Property Get Org_ID() As String
   Org_ID = m_Org_ID
End Property

Public Property Let Org_ID(ByVal sValue As String)
   m_Org_ID = sValue
End Property

Public Property Get UserID() As String
   UserID = m_sUserID
End Property

Public Property Let UserID(ByVal sValue As String)
   m_sUserID = sValue
End Property

Public Property Get UserName() As String
   UserName = m_sUserName
End Property

Public Property Let UserName(ByVal sValue As String)
   m_sUserName = sValue
End Property

Public Property Get FirstName() As String
   FirstName = m_sFirstName
End Property

Public Property Let FirstName(ByVal sValue As String)
   m_sFirstName = sValue
End Property

Public Property Get LastName() As String
   LastName = m_sLastName
End Property

Public Property Let LastName(ByVal sValue As String)
   m_sLastName = sValue
End Property

Public Property Get Org_FULL_ADDR() As String
   Org_FULL_ADDR = m_Org_FULL_ADDR
End Property

Public Property Let Org_FULL_ADDR(ByVal sValue As String)
   m_Org_FULL_ADDR = sValue
End Property

Public Property Get Org_SHORT_ADDR() As String
   Org_SHORT_ADDR = m_Org_SHORT_ADDR
End Property

Public Property Let Org_SHORT_ADDR(ByVal sValue As String)
   m_Org_SHORT_ADDR = sValue
End Property

Public Property Get PRV_CODE() As String
   PRV_CODE = m_PRV_CODE
End Property

Public Property Let PRV_CODE(ByVal sValue As String)
   m_PRV_CODE = sValue
End Property

Public Property Get PRV_NAME() As String
   PRV_NAME = m_PRV_NAME
End Property

Public Property Let PRV_NAME(ByVal sValue As String)
   m_PRV_NAME = sValue
End Property

Public Property Get IsOrgCenter() As Boolean
   If m_Org_Center = "Y" Then
      IsOrgCenter = True
   Else
      IsOrgCenter = False
   End If
   
End Property
