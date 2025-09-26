Attribute VB_Name = "modService"
Option Explicit

Private Const MODULE_NAME = "modService"

Public Type SEC_APP
   AppId As String
   AppCode As String
   AppName As String
End Type

Public Type DEP_APP_DEPLOY
   DepId As String
   DTMSHost As String
   DTMSPort As String
   AppId As String
   AppCode As String
   AppName As String
   AppVersion As String
   DeployDtm As String
   SetupFile As String
   CreateUser As String
   CreateDtm As String
End Type

Public Type ORG_REGION
   RegionCode As String
   RegionName As String
   Remark As String
   Status As String
   CreateUser As String
   CreateDtm As String
   UpdateUser As String
   UpdateDtm As String
End Type

Public Type ORG_PROVINCE
   PrvId As String
   PrvCode As String
   PrvName As String
   Remark As String
   Status As String
   CreateUser As String
   CreateDtm As String
   UpdateUser As String
   UpdateDtm As String
   RegionCode As String
   PrvNameEn As String
End Type

Public Sub SASC_Clear()
   Call g_SASC.ClearBuffer
End Sub

Public Function SASC_AddValue(Name As String, Value As String, ErrMsg As String, Optional ByVal Index As Long = -1) As Boolean
   If Not g_SASC.AddValue(Name, Value, Index) Then
      ErrMsg = g_SASC.ErrMsg
      Exit Function
   End If
   SASC_AddValue = True
End Function

Public Function SASC_CallService(ServiceName As String, ErrMsg As String, Optional ByVal TimeOut = 60) As Boolean
   If CStr(g_UserInfo.UserID) <> "" Then
      If Not SASC_AddValue("USER_ID", CStr(g_UserInfo.UserID), ErrMsg) Then Exit Function
   End If
   If g_UserInfo.UserName <> "" Then
      If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   End If
   If Not g_SASC.CallService(ServiceName, TimeOut) Then
      ErrMsg = g_SASC.ErrMsg
      Exit Function
   End If
   SASC_CallService = True
End Function

Public Function SASC_RetOK(ByRef ErrMsg As String) As Boolean
   SASC_RetOK = False
   If g_SASC.ReturnCode <> rcOK And g_SASC.ReturnCode <> 2009 Then
      If g_SASC.ReturnCode <> 2008 Then
         
      Else
         ErrMsg = g_SASC.fmtErrMsg
         Exit Function
      End If
      ErrMsg = g_SASC.fmtErrMsg
      Exit Function
   Else

   End If
   SASC_RetOK = True
End Function

Public Function SASC_PipeDecode(ByVal s As String) As String
   s = Replace$(s, "\1", "|")
   s = Replace$(s, "\2", "\")
   SASC_PipeDecode = s
End Function

Public Function SASC_GetToken(ByRef s As String) As String
   SASC_GetToken = SASC_PipeDecode(GetToken(s, "|"))
End Function

Public Function EMS_GetDTMWCommonProperty(ErrMsg As String, DTMWHost As String, DTMWPort As String) As Boolean
On Error GoTo ErrHandle
Dim lngRowCount As Long
Dim i As Long
Dim pCOLUMN_NAME As String
Dim pCOLUMN_VALUE As String
EMS_GetDTMWCommonProperty = False
   DTMWHost = ""
   DTMWPort = ""

   Call SASC_Clear
   If Not SASC_AddValue("COMMON_NAME", "DTMW_HOST", ErrMsg, 0) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("COMMON_NAME", "DTMW_PORT", ErrMsg, 1) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("ROW_COUNT", 2, ErrMsg) Then GoTo BEFORE_EXIT
   
   If Not SASC_CallService("EMS_LstCommonProperty", ErrMsg, g_lTOSearch) Then GoTo BEFORE_EXIT
   If Not SASC_RetOK(ErrMsg) Then GoTo BEFORE_EXIT

   lngRowCount = val(g_SASC.GetValue("ROW_COUNT"))
   For i = 0 To lngRowCount - 1
      pCOLUMN_NAME = g_SASC.GetValue("COMMON_NAME", i)
      pCOLUMN_VALUE = g_SASC.GetValue("COMMON_VALUE", i)
      Select Case pCOLUMN_NAME
         Case "DTMW_HOST": DTMWHost = pCOLUMN_VALUE
         Case "DTMW_PORT": DTMWPort = pCOLUMN_VALUE
      End Select
   Next
   
   EMS_GetDTMWCommonProperty = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EMS_GetDTMWCommonProperty")
   Err.Raise gErrhandler.LastErrNo, "EMS_GetDTMWCommonProperty", gErrhandler.LastErrMsg
End Function

Public Function EMS_LstCommonProperty(ErrMsg As String, DTMSHost As String, DTMSPort As String) As Boolean
On Error GoTo ErrHandle
Dim lngRowCount As Long
Dim i As Long
Dim pCOLUMN_NAME As String
Dim pCOLUMN_VALUE As String

   DTMSHost = ""
   DTMSPort = ""

   Call SASC_Clear
   If Not SASC_AddValue("COMMON_NAME", "DTMS_HOST", ErrMsg, 0) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("COMMON_NAME", "DTMS_PORT", ErrMsg, 1) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("ROW_COUNT", 2, ErrMsg) Then GoTo BEFORE_EXIT
   
   If Not SASC_CallService("EMS_LstCommonProperty", ErrMsg, g_lTOSearch) Then GoTo BEFORE_EXIT
   If Not SASC_RetOK(ErrMsg) Then GoTo BEFORE_EXIT

   lngRowCount = val(g_SASC.GetValue("ROW_COUNT"))
   For i = 0 To lngRowCount - 1
      pCOLUMN_NAME = g_SASC.GetValue("COMMON_NAME", i)
      pCOLUMN_VALUE = g_SASC.GetValue("COMMON_VALUE", i)
      Select Case pCOLUMN_NAME
         Case "DTMS_HOST": DTMSHost = pCOLUMN_VALUE
         Case "DTMS_PORT": DTMSPort = pCOLUMN_VALUE
      End Select
   Next
   
   EMS_LstCommonProperty = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EMS_LstCommonProperty")
   Err.Raise gErrhandler.LastErrNo, "EMS_LstCommonProperty", gErrhandler.LastErrMsg
End Function

Public Function SEC_LstApp(ErrMsg As String, aSecApp() As SEC_APP, nSecApp As Long) As Boolean
On Error GoTo ErrHandle
Dim lngRowCount As Long
Dim i As Long

   Erase aSecApp
   nSecApp = 0

   Call SASC_Clear
   If Not SASC_CallService("SEC_LstApp", ErrMsg, g_lTOSearch) Then GoTo BEFORE_EXIT
   If g_SASC.ReturnCode = rcRET_DATA_NOT_FOUND Then
      'Do Nothing
   ElseIf Not SASC_RetOK(ErrMsg) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(g_SASC.GetValue("RECORD_COUNT"))
   If lngRowCount > 0 Then
      ReDim aSecApp(0 To lngRowCount - 1)
      For i = 0 To lngRowCount - 1
         aSecApp(nSecApp).AppId = g_SASC.GetValue("APP_ID", i)
         aSecApp(nSecApp).AppCode = g_SASC.GetValue("APP_CODE", i)
         aSecApp(nSecApp).AppName = g_SASC.GetValue("APP_NAME", i)
         nSecApp = nSecApp + 1
      Next
   End If
   
   SEC_LstApp = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstApp")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstApp", gErrhandler.LastErrMsg
End Function

Public Function DEP_InsDeploy(ErrMsg As String, pAppDeploy As DEP_APP_DEPLOY, Optional ByVal bCheckOnly As Boolean = False) As Boolean
On Error GoTo ErrHandle

   Call SASC_Clear
   If Not SASC_AddValue("DTM_SERVER_IP", pAppDeploy.DTMSHost, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("DTM_SERVER_PORT", pAppDeploy.DTMSPort, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("APP_ID", pAppDeploy.AppId, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("APP_VERSION", pAppDeploy.AppVersion, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("START_DATETIME", pAppDeploy.DeployDtm, ErrMsg) Then GoTo BEFORE_EXIT
   If bCheckOnly Then
      If Not SASC_AddValue("CHECK_ONLY", "Y", ErrMsg) Then GoTo BEFORE_EXIT
   End If
   If Not SASC_CallService("DEP_InsDeploy", ErrMsg, g_lTOSearch) Then GoTo BEFORE_EXIT
   If Not SASC_RetOK(ErrMsg) Then GoTo BEFORE_EXIT

   pAppDeploy.DepId = g_SASC.GetValue("DEP_ID")
   
   DEP_InsDeploy = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DEP_InsDeploy")
   Err.Raise gErrhandler.LastErrNo, "DEP_InsDeploy", gErrhandler.LastErrMsg
End Function

Public Function DEP_LstDeploy(ErrMsg As String, ByVal sAppId As String, ByVal sAppVersion As String, ByVal sFromStartDate As String, ByVal sToStartDate As String, ByVal bCurrentVersion As Boolean, ByRef aAppDeploy() As DEP_APP_DEPLOY, ByRef nAppDeploy As Long) As Boolean
On Error GoTo ErrHandle
Dim sTmp As String
Dim lngRowCount As Long
Dim i As Long

   Erase aAppDeploy
   nAppDeploy = 0

   Call SASC_Clear
   If Not SASC_AddValue("APP_ID", sAppId, ErrMsg) Then GoTo BEFORE_EXIT
   If bCurrentVersion Then
      If Not SASC_AddValue("CURRENT_VERSION", "Y", ErrMsg) Then GoTo BEFORE_EXIT
   Else
      If Not SASC_AddValue("CURRENT_VERSION", "N", ErrMsg) Then GoTo BEFORE_EXIT
      If Not SASC_AddValue("APP_VERSION", sAppVersion, ErrMsg) Then GoTo BEFORE_EXIT
      If Not SASC_AddValue("FROM_START_DATE", sFromStartDate, ErrMsg) Then GoTo BEFORE_EXIT
      If Not SASC_AddValue("TO_START_DATE", sToStartDate, ErrMsg) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASC_CallService("DEP_LstDeploy", ErrMsg, g_lTOSearch) Then GoTo BEFORE_EXIT
   If g_SASC.ReturnCode = rcRET_DATA_NOT_FOUND Then
      'Do Nothing
   ElseIf Not SASC_RetOK(ErrMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(g_SASC.GetValue("ROW_COUNT"))
   If lngRowCount > 0 Then
      ReDim aAppDeploy(0 To lngRowCount - 1)
      For i = 0 To lngRowCount - 1
         sTmp = g_SASC.GetValue("RECORD", i)
         aAppDeploy(nAppDeploy).DepId = SASC_GetToken(sTmp)
         aAppDeploy(nAppDeploy).DTMSHost = SASC_GetToken(sTmp)
         aAppDeploy(nAppDeploy).DTMSPort = SASC_GetToken(sTmp)
         aAppDeploy(nAppDeploy).AppId = SASC_GetToken(sTmp)
         aAppDeploy(nAppDeploy).AppCode = SASC_GetToken(sTmp)
         aAppDeploy(nAppDeploy).AppName = SASC_GetToken(sTmp)
         aAppDeploy(nAppDeploy).AppVersion = SASC_GetToken(sTmp)
         aAppDeploy(nAppDeploy).DeployDtm = SASC_GetToken(sTmp)
         aAppDeploy(nAppDeploy).CreateUser = SASC_GetToken(sTmp)
         aAppDeploy(nAppDeploy).CreateDtm = SASC_GetToken(sTmp)
         nAppDeploy = nAppDeploy + 1
      Next
   End If
   
   DEP_LstDeploy = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DEP_LstDeploy")
   Err.Raise gErrhandler.LastErrNo, "DEP_LstDeploy", gErrhandler.LastErrMsg
End Function

Public Function ORG_LstPrv(ErrMsg As String, ByRef aProvince() As ORG_PROVINCE, ByRef nProvince As Long) As Boolean
On Error GoTo ErrHandle
Dim sTmp As String
Dim lngRowCount As Long
Dim i As Long

   Erase aProvince
   nProvince = 0

   Call SASC_Clear
   If Not SASC_CallService("ORG_LstPrv", ErrMsg, g_lTOSearch) Then GoTo BEFORE_EXIT
   If g_SASC.ReturnCode = rcRET_DATA_NOT_FOUND Then
      'Do Nothing
   ElseIf Not SASC_RetOK(ErrMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(g_SASC.GetValue("RECORD_COUNT"))
   If lngRowCount > 0 Then
      ReDim aProvince(0 To lngRowCount - 1)
      For i = 0 To lngRowCount - 1
         aProvince(nProvince).PrvId = g_SASC.GetValue("PRV_ID", i)
         aProvince(nProvince).PrvCode = g_SASC.GetValue("PRV_CODE", i)
         aProvince(nProvince).PrvName = g_SASC.GetValue("PRV_NAME", i)
         aProvince(nProvince).Remark = g_SASC.GetValue("REMARK", i)
         aProvince(nProvince).Status = g_SASC.GetValue("STATUS", i)
         aProvince(nProvince).CreateUser = g_SASC.GetValue("CREATE_USER", i)
         aProvince(nProvince).CreateDtm = g_SASC.GetValue("CREATE_DATETIME", i)
         aProvince(nProvince).UpdateUser = g_SASC.GetValue("UPDATE_USER", i)
         aProvince(nProvince).UpdateDtm = g_SASC.GetValue("CREATE_DATETIME", i)
         aProvince(nProvince).RegionCode = g_SASC.GetValue("REGION_CODE", i)
         aProvince(nProvince).PrvNameEn = g_SASC.GetValue("PRV_NAME_EN", i)
         nProvince = nProvince + 1
      Next
   End If
   
   ORG_LstPrv = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_LstPrv")
   Err.Raise gErrhandler.LastErrNo, "DEP_LstDeploy", gErrhandler.LastErrMsg
End Function

Public Function ORG_LstRegion(ErrMsg As String, ByRef aRegion() As ORG_REGION, ByRef nRegion As Long) As Boolean
On Error GoTo ErrHandle
Dim sTmp As String
Dim lngRowCount As Long
Dim i As Long

   Erase aRegion
   nRegion = 0

   Call SASC_Clear
   If Not SASC_CallService("ORG_LstRegion", ErrMsg, g_lTOSearch) Then GoTo BEFORE_EXIT
   If g_SASC.ReturnCode = rcRET_DATA_NOT_FOUND Then
      'Do Nothing
   ElseIf Not SASC_RetOK(ErrMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(g_SASC.GetValue("RECORD_COUNT"))
   If lngRowCount > 0 Then
      ReDim aRegion(0 To lngRowCount - 1)
      For i = 0 To lngRowCount - 1
         aRegion(nRegion).RegionCode = g_SASC.GetValue("REGION_CODE", i)
         aRegion(nRegion).RegionName = g_SASC.GetValue("REGION_NAME", i)
         aRegion(nRegion).Remark = g_SASC.GetValue("REMARK", i)
         aRegion(nRegion).Status = g_SASC.GetValue("STATUS", i)
         aRegion(nRegion).CreateUser = g_SASC.GetValue("CREATE_USER", i)
         aRegion(nRegion).CreateDtm = g_SASC.GetValue("CREATE_DATETIME", i)
         aRegion(nRegion).UpdateUser = g_SASC.GetValue("UPDATE_USER", i)
         aRegion(nRegion).UpdateDtm = g_SASC.GetValue("UPDATE_DATETIME", i)
         nRegion = nRegion + 1
      Next
   End If
   
   ORG_LstRegion = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_LstRegion")
   Err.Raise gErrhandler.LastErrNo, "DEP_LstDeploy", gErrhandler.LastErrMsg
End Function

Public Function SEC_LstClientRegister(ErrMsg As String, ByVal sFromOrgCode As String, ByVal sToOrgCode As String, ByVal sPrvId As String, _
   ByVal sOrgPortion As String, ByVal sMacAddress As String, ByVal sComputerName As String, _
   ByVal sLastAccessFrom As String, ByVal sLastAccessTo As String, ByVal sStatus As String, ByVal sDeployFlag As String, _
   ByVal sAppCode As String, ByVal sAppVersion As String, _
   ByVal sOrderBy As String, ByRef nRowCount As Long) As Boolean
On Error GoTo ErrHandle

   Call SASC_Clear
   If Not SASC_AddValue("FROM_ORG_CODE", sFromOrgCode, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("TO_ORG_CODE", sToOrgCode, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("PRV_ID", sPrvId, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("ORG_PORTION", sOrgPortion, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("MAC_ADDRESS", sMacAddress, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("COMPUTER_NAME", sComputerName, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("LAST_ACCESS_FROM", sLastAccessFrom, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("LAST_ACCESS_TO", sLastAccessTo, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("STATUS", sStatus, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("DEPLOY_FLAG", sDeployFlag, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("APP_CODE", sAppCode, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("APP_VERSION", sAppVersion, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("ORDER_BY", sOrderBy, ErrMsg) Then GoTo BEFORE_EXIT
   
   If Not SASC_CallService("SEC_LstClientRegister", ErrMsg, g_lTOSearch) Then GoTo BEFORE_EXIT
   If g_SASC.ReturnCode = rcRET_DATA_NOT_FOUND Then
      'Do Nothing
   ElseIf Not SASC_RetOK(ErrMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   nRowCount = val(g_SASC.GetValue("RECORD_COUNT"))
   
   SEC_LstClientRegister = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstClientRegister")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstClientRegister", gErrhandler.LastErrMsg
End Function

Public Function SEC_LstClientRegister_v2(ErrMsg As String, ByVal sFromOrgCode As String, ByVal sToOrgCode As String, ByVal sPrvId As String, _
   ByVal sOrgPortion As String, ByVal sMacAddress As String, ByVal sComputerName As String, _
   ByVal sLastAccessFrom As String, ByVal sLastAccessTo As String, ByVal sStatus As String, ByVal sDeployFlag As String, _
   ByVal sAppCode As String, ByVal sAppVersion As String, _
   ByVal sOrderBy As String, ByRef nRowCount As Long) As Boolean
On Error GoTo ErrHandle

   Call SASC_Clear
   If Not SASC_AddValue("FROM_ORG_CODE", sFromOrgCode, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("TO_ORG_CODE", sToOrgCode, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("PRV_ID", sPrvId, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("ORG_PORTION", sOrgPortion, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("MAC_ADDRESS", sMacAddress, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("COMPUTER_NAME", sComputerName, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("LAST_ACCESS_FROM", sLastAccessFrom, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("LAST_ACCESS_TO", sLastAccessTo, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("STATUS", sStatus, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("DEPLOY_FLAG", sDeployFlag, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("APP_CODE", sAppCode, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("APP_VERSION", sAppVersion, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("ORDER_BY", sOrderBy, ErrMsg) Then GoTo BEFORE_EXIT
   
   If Not SASC_CallService("SEC_LstClientRegister_v2", ErrMsg, g_lTOSearch) Then GoTo BEFORE_EXIT
   If g_SASC.ReturnCode = rcRET_DATA_NOT_FOUND Then
      'Do Nothing
   ElseIf Not SASC_RetOK(ErrMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   nRowCount = val(g_SASC.GetValue("ROW_COUNT"))
   
   SEC_LstClientRegister_v2 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstClientRegister_v2")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstClientRegister_v2", gErrhandler.LastErrMsg
End Function




