VERSION 5.00
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{B750E518-2B33-43CE-ACFC-35C4A52CD9EE}#3.0#0"; "DTMClient.ocx"
Begin VB.Form frmMain 
   Appearance      =   0  'Flat
   BackColor       =   &H00D5F8FB&
   BorderStyle     =   0  'None
   Caption         =   "โปรแกรม Deploy"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   ForeColor       =   &H00D5F8FB&
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9000
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer tmrSplash 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   390
      Top             =   7650
   End
   Begin DTMClient.DTMC DTMC1 
      Left            =   480
      Top             =   1290
      _ExtentX        =   1296
      _ExtentY        =   767
   End
   Begin SmartUI.SUIFrame fraLogin 
      Height          =   2220
      Left            =   7245
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   6165
      Width           =   4395
      _ExtentX        =   7752
      _ExtentY        =   3916
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   8421504
      bordercolor1    =   4210816
      bordercolor2    =   4210816
      bordercolor3    =   16384
      backcolor       =   16777215
      backstyle       =   1
      Begin VB.CommandButton cmdExitProg 
         Appearance      =   0  'Flat
         Caption         =   "จบโปรแกรม"
         Height          =   360
         Left            =   2520
         MaskColor       =   &H80000012&
         TabIndex        =   20
         Top             =   1560
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdLogin 
         Appearance      =   0  'Flat
         Caption         =   "เข้าสู่ระบบ"
         Enabled         =   0   'False
         Height          =   360
         Left            =   1155
         MaskColor       =   &H80000012&
         TabIndex        =   19
         Top             =   1560
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   420
         Left            =   585
         TabIndex        =   16
         Top             =   585
         Width           =   3105
         _ExtentX        =   5477
         _ExtentY        =   741
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1000"
         caption         =   "ชื่อผู้ใช้ : "
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPassword 
         Height          =   420
         Left            =   585
         TabIndex        =   17
         Top             =   1005
         Width           =   3105
         _ExtentX        =   5477
         _ExtentY        =   741
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   "*"
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1000"
         caption         =   "รหัสผ่าน : "
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
   End
   Begin VB.PictureBox picVerBar 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   8280
      Left            =   780
      ScaleHeight     =   8280
      ScaleWidth      =   285
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   375
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.PictureBox picStatusbar 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BackColor       =   &H00199300&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   400
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12000
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   8595
      Width           =   12000
      Begin VB.Timer tmrStatusbar 
         Interval        =   1000
         Left            =   4950
         Top             =   0
      End
      Begin VB.Label lblStatusbar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   4
         Left            =   11450
         TabIndex        =   9
         Top             =   120
         Width           =   450
      End
      Begin VB.Label lblStatusbar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "เวอร์ชัน : "
         ForeColor       =   &H80000008&
         Height          =   270
         Index           =   3
         Left            =   9735
         TabIndex        =   8
         Top             =   120
         Width           =   1560
      End
      Begin VB.Label lblStatusbar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "หน้าจอ : "
         ForeColor       =   &H80000008&
         Height          =   270
         Index           =   2
         Left            =   7395
         TabIndex        =   7
         Top             =   120
         Width           =   1890
      End
      Begin VB.Label lblStatusbar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H80000008&
         Height          =   270
         Index           =   1
         Left            =   2625
         TabIndex        =   6
         Top             =   120
         Width           =   1875
      End
      Begin VB.Label lblStatusbar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ใช้ : "
         ForeColor       =   &H80000008&
         Height          =   270
         Index           =   0
         Left            =   675
         TabIndex        =   5
         Top             =   120
         Width           =   1440
      End
   End
   Begin VB.PictureBox picTitle 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H001B6B01&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12000
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   12000
      Begin VB.CommandButton cmdExit 
         Appearance      =   0  'Flat
         BackColor       =   &H001B6B01&
         Height          =   330
         Left            =   11580
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   45
         Width           =   360
      End
      Begin VB.CommandButton cmdHide 
         Appearance      =   0  'Flat
         BackColor       =   &H001B6B01&
         Height          =   330
         Left            =   11220
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   45
         Width           =   360
      End
      Begin VB.Label lblFormCaption 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "โปรแกรม Deploy"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   4
         Top             =   60
         Width           =   1350
      End
   End
   Begin VB.PictureBox fraMain 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   4095
      Left            =   3773
      ScaleHeight     =   4095
      ScaleWidth      =   4455
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   2280
      Visible         =   0   'False
      Width           =   4455
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "กำหนดวันและเวลาในการส่งข้อมูล"
         BeginProperty Font 
            Name            =   "CordiaUPC"
            Size            =   14.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Index           =   0
         Left            =   105
         TabIndex        =   21
         Top             =   2400
         Width           =   4170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "ออกจากโปรแกรม"
         BeginProperty Font 
            Name            =   "CordiaUPC"
            Size            =   14.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Index           =   4
         Left            =   100
         TabIndex        =   15
         Top             =   3180
         Width           =   4170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตรวจสอบสถานะการ Deploy"
         BeginProperty Font 
            Name            =   "CordiaUPC"
            Size            =   14.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Index           =   2
         Left            =   100
         TabIndex        =   13
         Top             =   810
         Width           =   4170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "จัดการ Deploy"
         BeginProperty Font 
            Name            =   "CordiaUPC"
            Size            =   14.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Index           =   1
         Left            =   100
         TabIndex        =   12
         Top             =   15
         Width           =   4170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "จัดการ Node"
         BeginProperty Font 
            Name            =   "CordiaUPC"
            Size            =   14.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Index           =   3
         Left            =   105
         Picture         =   "frmMain.frx":1272
         TabIndex        =   14
         Top             =   1605
         Width           =   4170
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmMain"
Private Const OBJECT_CODE As String = "DEPS001"

Private mLock As clsLockUI
Private m_isLogin As Boolean

Private WithEvents m_ShellHook As CShellHookEvent
Attribute m_ShellHook.VB_VarHelpID = -1

Private Function Assign_Permission(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   Dim Service As String
   
   Assign_Permission = False
   
   If g_LkAdminForApp.Count = 0 Then
      cmdMain(0).Enabled = False
      cmdMain(1).Enabled = False
      cmdMain(2).Enabled = False
      cmdMain(3).Enabled = False
      Assign_Permission = True
      Exit Function
   End If
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
      If Not SASC_AddValue("APP_ID", g_UserInfo.AppId, ErrMsg) Then Exit Function
      If Not SASC_AddValue("APP_CODE", g_UserInfo.AppCode, ErrMsg) Then Exit Function
      Service = "SEC_GetPermission"
   Else
      Service = "SEC_GetAdminPerm"
   End If
   If Not SASC_AddValue("OBJ_CODE", OBJECT_CODE, ErrMsg) Then Exit Function
   
   'Call service
   If Not SASC_CallService(Service, ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      Select Case g_SASC.GetValue("SERVICE_CODE", i)
         Case "SECS002"
            cmdMain(0).Enabled = IIf(g_SASC.GetValue("STATUS", i) = SERVICE_ENABLE, True, False)
            
         Case "SECS003"
            cmdMain(1).Enabled = IIf(val(g_SASC.GetValue("STATUS", i)) = SERVICE_ENABLE, True, False)
            
         Case "SECS004"
            cmdMain(2).Enabled = IIf(val(g_SASC.GetValue("STATUS", i)) = SERVICE_ENABLE, True, False)
            
         Case "SECS005"
            cmdMain(3).Enabled = IIf(val(g_SASC.GetValue("STATUS", i)) = SERVICE_ENABLE, True, False)
            
         Case "SECR000"
            cmdMain(5).Enabled = IIf(val(g_SASC.GetValue("STATUS", i)) = SERVICE_ENABLE, True, False)
         
         Case "SECS006"
            cmdMain(6).Enabled = IIf(val(g_SASC.GetValue("STATUS", i)) = SERVICE_ENABLE, True, False)
      End Select
   Next i
      
   Assign_Permission = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Assign_Permission")
   Err.Raise gErrhandler.LastErrNo, "Assign_Permission", gErrhandler.LastErrMsg
End Function

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExitProg_Click()
   Unload Me
End Sub

Private Sub cmdHide_Click()
On Error GoTo ErrHandle
   Me.WindowState = vbMinimized
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdHide_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdLogin_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sErrMsg As String
Dim Obj As Object

   Set Obj = txtPassword
   If Not Login(txtUser.Text, txtPassword.Text, sErrMsg, Obj) Then
      Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
      If Not (Obj Is Nothing) Then
         mLock.UnlockUI
         Obj.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   fraMain.Visible = True
'   lblBanner.Visible = False
   fraLogin.Visible = False
   frmMain.lblStatusbar(0).Caption = "ผู้ใช้ : " & g_UserInfo.UserName
   
   Reg_SaveConfig
'   lblBanner.Visible = False
   m_isLogin = True
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdLogin_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub


Private Function Login(ByVal UserName As String, ByVal Password As String, ByRef ErrMsg As String, Obj As Object) As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim i As Long, n As Long

   Login = False
   'Pre Condition
   If Len(UserName) = 0 Then
      ErrMsg = MSG_SEC_ERR_0001
      Set Obj = txtUser
      Exit Function
   End If
   
   If Len(Password) = 0 Then
      ErrMsg = MSG_SEC_ERR_0002
      Set Obj = txtPassword
      Exit Function
   End If
   
   'Prepair service input
   Call SASC_Clear
   If Not SASC_AddValue("USER_NAME", UserName, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("USER_PASSWORD", Password, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("APP_CODE", APP_CODE, ErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("APP_VERSION", g_sAppVersion, ErrMsg) Then GoTo BEFORE_EXIT
   
   'Call service
   If Not SASC_CallService("DOH_Authenticate", ErrMsg, g_lTOSearch) Then GoTo BEFORE_EXIT
   If Not SASC_RetOK(ErrMsg) Then GoTo BEFORE_EXIT
   
   g_UserInfo.UserID = g_SASC.GetValue("USER_ID")
   g_UserInfo.UserName = g_SASC.GetValue("USER_NAME")
   g_UserInfo.AppId = g_SASC.GetValue("APP_ID")
   g_UserInfo.AppCode = g_SASC.GetValue("APP_CODE")
   
   'Status
   g_lkStatus.Output_Clear
   g_lkStatus.Output_Add "CODE"
   g_lkStatus.Output_Add "DESC"
   g_lkStatus.ManualAdd "Y", "Y", "ใช้"
   g_lkStatus.ManualAdd "N", "N", "ยกเลิก"
   g_lkStatus.RebuildIndex
   
'   'DOH_Org
'   Set g_LkOrg.CAppSvrObj = g_SASC
'   g_LkOrg.ServiceName = "ORG_LstOrg"
'   g_LkOrg.Input_Clear
'   g_LkOrg.Input_Add "USER_ID", g_UserInfo.UserID
'   g_LkOrg.Input_Add "USER_NAME", g_UserInfo.UserName
'   g_LkOrg.Output_Clear
'   g_LkOrg.Output_Add "ORG_NAME"
'   g_LkOrg.Key_Clear
'   g_LkOrg.Key_Add "ORG_ID"
'   If Not g_LkOrg.QueryData Then
'      ErrMsg = g_LkOrg.ErrMsg
'      GoTo BEFORE_EXIT
'   End If
   
   'DOH_Province
'   Set g_LkProvince.CAppSvrObj = g_SASC
'   g_LkProvince.ServiceName = "ORG_LstPrv"
'   g_LkProvince.Input_Clear
'   g_LkProvince.Input_Add "USER_ID", g_UserInfo.UserID
'   g_LkProvince.Input_Add "USER_NAME", g_UserInfo.UserName
'   g_LkProvince.Output_Clear
'   g_LkProvince.Output_Add "PRV_ID"
'   g_LkProvince.Output_Add "PRV_CODE"
'   g_LkProvince.Output_Add "PRV_NAME"
'   g_LkProvince.Output_Add "REGION_CODE"
'   g_LkProvince.Output_Add "STATUS"
'   g_LkProvince.Key_Clear
'   g_LkProvince.Key_Add "PRV_ID"
   
   'DOH_Reion
'   Set g_LkRegion.CAppSvrObj = g_SASC
'   g_LkRegion.ServiceName = "ORG_LstRegion"
'   g_LkRegion.Input_Clear
'   g_LkRegion.Input_Add "USER_ID", g_UserInfo.UserID
'   g_LkRegion.Input_Add "USER_NAME", g_UserInfo.UserName
'   g_LkRegion.Output_Clear
'   g_LkRegion.Output_Add "REGION_CODE"
'   g_LkRegion.Output_Add "REGION_NAME"
'   g_LkRegion.Output_Add "STATUS"
'   g_LkRegion.Key_Clear
'   g_LkRegion.Key_Add "REGION_CODE"
   
   'SEC_Application
'   Set g_LkApp.CAppSvrObj = g_SASC
'   g_LkApp.ServiceName = "SEC_LstApp"
'   g_LkApp.Input_Clear
'   g_LkApp.Input_Add "USER_ID", g_UserInfo.UserID
'   g_LkApp.Input_Add "USER_NAME", g_UserInfo.UserName
'   g_LkApp.Output_Clear
'   g_LkApp.Output_Add "APP_ID"
'   g_LkApp.Output_Add "APP_CODE"
'   g_LkApp.Output_Add "APP_NAME"
'   g_LkApp.Key_Clear
'   g_LkApp.Key_Add "APP_ID"
'   If Not g_LkApp.QueryData Then
'      ErrMsg = g_LkApp.ErrMsg
'      GoTo BEFORE_EXIT
'   End If
   
'   Set g_LkAdminForApp.CAppSvrObj = g_SASC
'   g_LkAdminForApp.ServiceName = "SEC_GetAdminGroup"
'   g_LkAdminForApp.Input_Clear
'   g_LkAdminForApp.Input_Add "USER_ID", g_UserInfo.UserID
'   g_LkAdminForApp.Input_Add "USER_NAME", g_UserInfo.UserName
'   g_LkAdminForApp.Output_Clear
'   g_LkAdminForApp.Output_Add "APP_ID"
'   g_LkAdminForApp.Output_Add "APP_CODE"
'   g_LkAdminForApp.Output_Add "APP_NAME"
'   g_LkAdminForApp.SgOutput_Clear
'   g_LkAdminForApp.SgOutput_Add "ADMIN_SEC_FLAG"
'   g_LkAdminForApp.Key_Clear
'   g_LkAdminForApp.Key_Add "APP_ID"
'   If Not g_LkAdminForApp.QueryData Then
'      ErrMsg = g_LkAdminForApp.ErrMsg
'      GoTo BEFORE_EXIT
'   End If
      
   'Assign main menu permission
'   m_Splash.SetInfo "Assign main menu permission"
'   If Not Assign_Permission(ErrMsg) Then Exit Function
      
   fraMain.Visible = True
   fraLogin.Visible = False
   frmMain.lblStatusbar(0).Caption = "ชื่อผู้ใช้ : " & g_UserInfo.UserName
   Login = True
        
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Login")
   Err.Raise gErrhandler.LastErrNo, "Login", gErrhandler.LastErrMsg
End Function


Private Sub cmdMain_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Dim frm As Form
   
   Call Show_MainMenu
   Select Case Index
      Case 0
         Set frm = New frmDOHDEP001
      Case 1
         Set frm = New frmDOHDEP003
      Case 2
         Set frm = New frmDOHDEP004
      Case 3
         Set frm = New frmDOHDEP005
      Case 4
         mLock.UnlockUI
         Unload Me
         Exit Sub
   End Select
   
   If Not (frm Is Nothing) Then
      Screen.MousePointer = vbHourglass
      Call OpenFormChild(frm)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Screen.MousePointer = vbDefault
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMain_Click")
   mLock.UnlockUI
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
Static bInitialized As Boolean
   
   If Not bInitialized Then
      bInitialized = True
      txtUser.SetFocus
      Screen.MousePointer = vbDefault
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   Err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo ErrHandle

   If (UnloadMode = vbFormCode) And m_isLogin Then
      If ShowMsg(MSG_SEC_ERR_0028, vbQuestion + vbOKCancel) = vbCancel Then
         Cancel = True
      End If
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_QueryUnload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If (Shift And vbAltMask) And KeyCode = vbKeyF4 Then
      Unload Me
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub Form_Load()
On Error GoTo ErrHandle
Dim s As String
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Call Theme_SetForm(Me)
'   lblBanner.Caption = ""

   If gRuntime Then
      Set m_ShellHook = modShellHook.ShellHookEvent
   End If
         
   fraMain.BackColor = COLOR_FORM_BACKCOLOR
   picTitle.Picture = LoadResPicture("TITLE_BAR", vbResBitmap)
   picStatusbar.Picture = LoadResPicture("STATUS_BAR", vbResBitmap)
   picVerBar.Picture = LoadResPicture("VERTICLE_BAR", vbResBitmap)
   
   cmdHide.Picture = LoadResPicture("CMD_HIDE", vbResBitmap)
   WINDOW_ClipConner cmdHide.hWnd, 2, 1, 1
   cmdExit.Picture = LoadResPicture("CMD_CLOSE", vbResBitmap)
   WINDOW_ClipConner cmdExit.hWnd, 2, 1, 1
   frmMain.lblFormCaption = MAIN_SCREEN_CAPTION & " - เมนูหลัก"
   frmMain.lblStatusbar(3).Caption = "เวอร์ชั่น : " & g_sAppVersion
   frmMain.lblStatusbar(2).Caption = "หน้าจอ : " & Me.ObjCode
   
   s = modSysUtil.GetLocaleInfo(GetKeyboardLocaleID(), LOCALE_SISO639LANGNAME)
   frmMain.lblStatusbar(4).Caption = UCase$(s)
   
   Form_ShowTaskIcon Me.hWnd
   'Init user
   txtUser.Text = g_UserInfo.UserName

'   lblBanner.Visible = True
'   lblBanner.Caption = "ประกาศ" & vbCrLf & vbTab & g_sAppVersion
   cmdLogin.Enabled = True
      
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub



Public Property Get ObjCode()
   ObjCode = OBJECT_CODE
End Property





Private Sub Form_Paint()
On Error GoTo ErrHandle
    BitBlt Me.hdc, 0, 27, 5, 546, picVerBar.hdc, 0, 0, SRCCOPY
    BitBlt Me.hdc, 795, 27, 5, 546, picVerBar.hdc, 0, 0, SRCCOPY
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Paint")
   Err.Raise gErrhandler.LastErrNo, "Form_Paint", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set mLock = Nothing
   Set g_lkStatus = Nothing
   Set g_LkOrg = Nothing
   Set g_LkApp = Nothing
   Set g_LkAdminForApp = Nothing
   Set g_LkProvince = Nothing
   Set g_LkRegion = Nothing
   
   If gRuntime Then
      Call modShellHook.TerminateHook
      
      Set m_ShellHook = Nothing
   End If
   
   If Not (frmSASC5 Is Nothing) Then
      g_SASC.DisConnect
      Set g_SASC = Nothing
      Unload frmSASC5
   End If
   Set frmMain = Nothing
   
   'End Application
   End
End Sub


Private Sub lblFormCaption_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   Form_Move Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "lblFormCaption_MouseDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub picTitle_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   Form_Move Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "picTitle_MouseDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub tmrStatusbar_Timer()
On Error GoTo ErrHandle
   Dim d As Date
   
   d = Now
   
   frmMain.lblStatusbar(1).Caption = Format(day(d), "00") & "/" & Format(month(d), "00") & "/" & (year(d) + 543) & " " & Format(Hour(d), "00") & ":" & Format(Minute(d), "00") & ":" & Format(Second(d), "00")
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "tmrStatusbar_Timer")
   Err.Raise gErrhandler.LastErrNo, "tmrStatusbar_Timer", gErrhandler.LastErrMsg
End Sub



Public Function GetCheckVersion(ByRef Announce As String, ByRef Msg As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String


   GetCheckVersion = False
   

   If Not SASC_AddValue("APP_CODE", APP_CODE, Msg) Then Exit Function
   If Not SASC_AddValue("APP_VERSION", g_sAppVersion, Msg) Then Exit Function
   'Call service
   If Not SASC_CallService("SEC_CheckVersion", Msg, g_lTOSearch) Then
      Msg = "ไม่สามารถ check version ได้"
      Exit Function
   End If
   sData = g_SASC.GetValue("RET_CODE")
   'Announce  = g_SASC.GetValue("APP_MSG")
   If val(sData) = 0 Then '0 - Application is current version
      GetCheckVersion = True
      Announce = g_SASC.GetValue("APP_MSG")
      Msg = ""
   ElseIf val(sData) = 1 Then '1 - Applicaton is older version but allow to use.
      GetCheckVersion = True
      Announce = g_SASC.GetValue("MSG")
      Msg = g_SASC.GetValue("APP_VERSION_MSG")
   ElseIf val(sData) = 2 Then '2 - Application is older version and not allow to use.
      Msg = g_SASC.GetValue("APP_VERSION_MSG")
   Else
      Msg = g_SASC.GetValue("RET_MSG")
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCheckVersion")
   Err.Raise gErrhandler.LastErrNo, "GetCheckVersion", gErrhandler.LastErrMsg

End Function

Private Sub txtPassword_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
      KeyAscii = 0
      Call cmdLogin_Click
   End If
End Sub

Private Sub m_ShellHook_LanguageChange(ByVal LocID As Long)
   Dim s As String
   s = modSysUtil.GetLocaleInfo(LocID, LOCALE_SISO639LANGNAME)
   frmMain.lblStatusbar(4).Caption = UCase$(s)
End Sub
