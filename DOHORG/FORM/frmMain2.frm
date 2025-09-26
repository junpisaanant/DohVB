VERSION 5.00
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{B750E518-2B33-43CE-ACFC-35C4A52CD9EE}#3.0#0"; "DTMClient.ocx"
Begin VB.Form frmMain2 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   Icon            =   "frmMain2.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   9000
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   Begin DTMClient.DTMC DTMC1 
      Left            =   2460
      Top             =   5610
      _ExtentX        =   1085
      _ExtentY        =   979
   End
   Begin VB.PictureBox fraMain 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5895
      Left            =   3780
      ScaleHeight     =   5895
      ScaleWidth      =   4455
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   1500
      Visible         =   0   'False
      Width           =   4455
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
         Left            =   120
         TabIndex        =   11
         Top             =   4875
         Width           =   4170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "การตั้งค่าประจำระบบ"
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
         Left            =   120
         TabIndex        =   9
         Top             =   3285
         Width           =   4170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "ข้อมูลจังหวัด"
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
         Left            =   120
         TabIndex        =   7
         Top             =   1710
         Width           =   4170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "จัดการผู้ใช้"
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
         Left            =   120
         TabIndex        =   6
         Top             =   915
         Width           =   4170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "ทะเบียนศูนย์เครื่องจักรกล"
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
         Left            =   120
         Picture         =   "frmMain2.frx":0442
         TabIndex        =   5
         Top             =   120
         Width           =   4170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายงาน"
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
         Index           =   5
         Left            =   120
         TabIndex        =   10
         Top             =   4080
         Width           =   4170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "กำหนดความยาวรหัสผ่าน"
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
         Index           =   6
         Left            =   120
         TabIndex        =   8
         Top             =   2490
         Width           =   4170
      End
   End
   Begin VB.PictureBox picStatusbar 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BackColor       =   &H00199300&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   400
      Left            =   0
      Picture         =   "frmMain2.frx":1696
      ScaleHeight     =   405
      ScaleWidth      =   12000
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   8595
      Width           =   12000
      Begin VB.Timer tmrStatusbar 
         Interval        =   1000
         Left            =   5055
         Top             =   120
      End
      Begin VB.Label lblStatusbar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   4
         Left            =   11450
         TabIndex        =   19
         Top             =   120
         Width           =   450
      End
      Begin VB.Label lblStatusbar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้ใช้ : "
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   0
         Left            =   675
         TabIndex        =   12
         Top             =   120
         Width           =   1440
      End
      Begin VB.Label lblStatusbar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   1
         Left            =   2625
         TabIndex        =   13
         Top             =   120
         Width           =   1875
      End
      Begin VB.Label lblStatusbar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "หน้าจอ : "
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   2
         Left            =   7395
         TabIndex        =   20
         Top             =   120
         Width           =   1860
      End
      Begin VB.Label lblStatusbar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "เวอร์ชัน : "
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   3
         Left            =   9735
         TabIndex        =   18
         Top             =   120
         Width           =   1560
      End
   End
   Begin VB.PictureBox picVerBar 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   8250
      Left            =   1125
      ScaleHeight     =   8250
      ScaleWidth      =   285
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   1005
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.PictureBox picTitle 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H001B6B01&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12000
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   0
      Width           =   12000
      Begin VB.CommandButton cmdHide 
         Appearance      =   0  'Flat
         BackColor       =   &H001B6B01&
         Height          =   330
         Left            =   11220
         Style           =   1  'Graphical
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   45
         Width           =   360
      End
      Begin VB.CommandButton cmdExit 
         Appearance      =   0  'Flat
         BackColor       =   &H001B6B01&
         Height          =   330
         Left            =   11580
         Style           =   1  'Graphical
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   45
         Width           =   360
      End
      Begin VB.Label lblFormCaption 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ระบบจัดการหน่วยงานและผู้ใช้"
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
         TabIndex        =   15
         Top             =   60
         Width           =   2070
      End
   End
   Begin SmartUI.SUIFrame fraLogin 
      Height          =   2220
      Left            =   7245
      TabIndex        =   3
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
      bordercolor1    =   8421504
      bordercolor2    =   14737632
      bordercolor3    =   8421504
      backcolor       =   16777215
      backstyle       =   1
      Begin VB.CommandButton cmdExitProc 
         Appearance      =   0  'Flat
         Caption         =   "จบโปรแกรม"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   2460
         MaskColor       =   &H80000012&
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   1605
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdLogin 
         Appearance      =   0  'Flat
         Caption         =   "เข้าสู่ระบบ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1095
         MaskColor       =   &H80000012&
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   1605
         WhatsThisHelpID =   2
         Width           =   1185
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   420
         Left            =   570
         TabIndex        =   0
         Top             =   585
         Width           =   2910
         _ExtentX        =   5133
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
         backcolor       =   16777215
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
         textbackcolor   =   16777152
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
         Left            =   570
         TabIndex        =   1
         Top             =   1005
         Width           =   2910
         _ExtentX        =   5133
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
         backcolor       =   16777215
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
   Begin VB.Label lblBanner 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "lblBanner"
      BeginProperty Font 
         Name            =   "CordiaUPC"
         Size            =   15.75
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   2775
      Left            =   1920
      TabIndex        =   23
      Top             =   1560
      Visible         =   0   'False
      Width           =   8130
   End
End
Attribute VB_Name = "frmMain2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmMain2"
Private Const OBJECT_CODE As String = "ORGS001"
Private frm As Form
Private mLock As clsLockUI

Private m_isLogin As Boolean

Private WithEvents m_ShellHook As CShellHookEvent
Attribute m_ShellHook.VB_VarHelpID = -1

Public Property Get ObjCode()
   ObjCode = OBJECT_CODE
End Property




Private Function Assign_Permission(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   
   Assign_Permission = False
         
   'Prepair service input
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", g_UserInfo.AppID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", g_UserInfo.AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_CODE", OBJECT_CODE, ErrMsg) Then Exit Function
   
   'Call service
   If Not SASC_CallService("SEC_GetPermission", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      Select Case g_SASC.GetValue("SERVICE_CODE", i)
         Case "ORGS002"
            cmdMain(0).Enabled = val(g_SASC.GetValue("STATUS", i))
         Case "ORGS003"
            cmdMain(1).Enabled = val(g_SASC.GetValue("STATUS", i))
         Case "ORGS004"
            cmdMain(2).Enabled = val(g_SASC.GetValue("STATUS", i))
         Case "ORGS005"
            cmdMain(3).Enabled = val(g_SASC.GetValue("STATUS", i))
         Case "ORGR000"
            cmdMain(5).Enabled = val(g_SASC.GetValue("STATUS", i))
      End Select
   Next i
   
   Assign_Permission = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Assign_Permission")
   Err.Raise gErrhandler.LastErrNo, "Assign_Permission", gErrhandler.LastErrMsg
End Function


Private Function Login(ByVal UserName As String, ByVal Password As String, ByRef ErrMsg As String, Obj As Object) As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim i As Long, n As Long
Dim arr(0 To 1) As String

   Login = False
   'Pre Condition
   If Len(UserName) = 0 Then
      ErrMsg = MSG_ORG_ERR_0001
      Set Obj = txtUser
      Exit Function
   End If
   
   If Len(Password) = 0 Then
      ErrMsg = MSG_ORG_ERR_0002
      Set Obj = txtUser
      Exit Function
   End If
   
   'Prepair service input
   If Not SASC_AddValue("USER_NAME", UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_PASSWORD", Password, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", APP_CODE, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_VERSION", g_sAppVersion, ErrMsg) Then Exit Function
   
   'Call service
   'If Not SASC_CallService("SEC_Login", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_CallService("DOH_Authenticate", ErrMsg, g_lTOSearch) Then Exit Function
   
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   
   g_UserInfo.UserID = g_SASC.GetValue("USER_ID")
   g_UserInfo.UserName = g_SASC.GetValue("USER_NAME")
   g_UserInfo.AppID = g_SASC.GetValue("APP_ID")
   g_UserInfo.AppCode = g_SASC.GetValue("APP_CODE")
   
   'Load public lookup object
   'Status
   g_lkStatus.Output_Clear
   g_lkStatus.Output_Add "CODE"
   g_lkStatus.Output_Add "DESC"
   g_lkStatus.ManualAdd "Y", "Y", "ใช้"
   g_lkStatus.ManualAdd "N", "N", "ยกเลิก"
   g_lkStatus.RebuildIndex
   'DOH_Org
   Set g_LkOrg.CAppSvrObj = g_SASC
   g_LkOrg.ServiceName = "ORG_LstOrg"
   g_LkOrg.Input_Clear
   g_LkOrg.Input_Add "USER_ID", g_UserInfo.UserID
   g_LkOrg.Input_Add "USER_NAME", g_UserInfo.UserName
   g_LkOrg.Output_Clear
   g_LkOrg.Output_Add "ORG_NAME"
   g_LkOrg.Key_Clear
   g_LkOrg.Key_Add "ORG_ID"
   
   'DOH_Org_Level
   Set g_LkOrgLevel.CAppSvrObj = g_SASC
   g_LkOrgLevel.ServiceName = "ORG_LstOrgLevel"
   g_LkOrgLevel.Input_Clear
   g_LkOrgLevel.Input_Add "USER_ID", g_UserInfo.UserID
   g_LkOrgLevel.Input_Add "USER_NAME", g_UserInfo.UserName
   g_LkOrgLevel.Output_Clear
   g_LkOrgLevel.Output_Add "ORG_LEVEL_NAME"
   g_LkOrgLevel.Key_Clear
   g_LkOrgLevel.Key_Add "ORG_LEVEL"
   
   'DOH_ORG_TASK
   Set g_LkOrgTask.CAppSvrObj = g_SASC
   g_LkOrgTask.ServiceName = "ORG_LstTaskOrg"
   g_LkOrgTask.Input_Clear
   g_LkOrgTask.Input_Add "USER_ID", g_UserInfo.UserID
   g_LkOrgTask.Input_Add "USER_NAME", g_UserInfo.UserName
   g_LkOrgTask.Output_Clear
   g_LkOrgTask.Output_Add "ORG_TASK_CODE"
   g_LkOrgTask.Output_Add "ORG_TASK_NAME"
   g_LkOrgTask.Key_Clear
   g_LkOrgTask.Key_Add "ORG_TASK_CODE"
   
   'DOH_ORG_TYPE
   Set g_LkOrgType.CAppSvrObj = g_SASC
   g_LkOrgType.ServiceName = "ORG_LstOrgType"
   g_LkOrgType.Input_Clear
   g_LkOrgType.Input_Add "USER_ID", g_UserInfo.UserID
   g_LkOrgType.Input_Add "USER_NAME", g_UserInfo.UserName
   g_LkOrgType.Output_Clear
   g_LkOrgType.Output_Add "ORG_TYPE_CODE"
   g_LkOrgType.Output_Add "ORG_TYPE_NAME"
   g_LkOrgType.Key_Clear
   g_LkOrgType.Key_Add "ORG_TYPE_CODE"
   
   'OrgCenter
   g_LkOrgCenter.Output_Clear
   g_LkOrgCenter.Output_Add "CODE"
   g_LkOrgCenter.Output_Add "DESC"
   g_LkOrgCenter.ManualAdd "Y", "Y", "ส่วนกลาง"
   g_LkOrgCenter.ManualAdd "N", "N", "ภูมิภาค"
   g_LkOrgCenter.RebuildIndex
   
   'DOH_Province
   Set g_LkProvince.CAppSvrObj = g_SASC
   g_LkProvince.ServiceName = "ORG_LstPrv"
   g_LkProvince.Input_Clear
   g_LkProvince.Input_Add "USER_ID", g_UserInfo.UserID
   g_LkProvince.Input_Add "USER_NAME", g_UserInfo.UserName
   g_LkProvince.Output_Clear
   g_LkProvince.Output_Add "PRV_ID"
   g_LkProvince.Output_Add "PRV_CODE"
   g_LkProvince.Output_Add "PRV_NAME"
   g_LkProvince.Output_Add "REGION_CODE"
   g_LkProvince.Output_Add "STATUS"
   g_LkProvince.Key_Clear
   g_LkProvince.Key_Add "PRV_ID"
   
   'DOH_Reion
   Set g_LkRegion.CAppSvrObj = g_SASC
   g_LkRegion.ServiceName = "ORG_LstRegion"
   g_LkRegion.Input_Clear
   g_LkRegion.Input_Add "USER_ID", g_UserInfo.UserID
   g_LkRegion.Input_Add "USER_NAME", g_UserInfo.UserName
   g_LkRegion.Output_Clear
   g_LkRegion.Output_Add "REGION_CODE"
   g_LkRegion.Output_Add "REGION_NAME"
   g_LkRegion.Output_Add "STATUS"
   g_LkRegion.Key_Clear
   g_LkRegion.Key_Add "REGION_CODE"
   
   
   'Assign main menu permission
   If Not Assign_Permission(ErrMsg) Then Exit Function
      
   fraMain.Visible = True
   fraLogin.Visible = False
   frmMain2.lblStatusbar(0).Caption = "ผู้ใช้ : " & g_UserInfo.UserName
   
   Login = True
        
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Login")
   Err.Raise gErrhandler.LastErrNo, "Login", gErrhandler.LastErrMsg
End Function

Private Sub cmdExitProc_Click()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExitProc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdLogin_Click()
On Error GoTo ErrHandle
   Dim s As String
   Dim Obj As Object
   
   mLock.LockUI
   If Login(UCase(txtUser.Text), txtPassword.Text, s, Obj) Then
      Reg_SaveConfig
      m_isLogin = True
      lblBanner.Visible = False
   Else
      Call ShowMsg(s, vbInformation, g_SASC.fmtDBErrMsg)
      If Not (Obj Is Nothing) Then
         mLock.UnlockUI
         Obj.SetFocus
      End If
   End If
   Me.ZOrder
   mLock.UnlockUI
   DoEvents
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdLogin_Click")
   MsgBox gErrhandler.LastErrMsg
   mLock.UnlockUI
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdMain_Click(Index As Integer)
On Error GoTo ErrHandle
   mLock.LockUI
   Select Case Index
      Case 0
         Set frm = New frmDOHSEC005
         
      Case 1
         Set frm = New frmDOHSEC006
         
      Case 2
         Set frm = New frmDOHSEC007
         
      Case 3
         Set frm = New frmDOHSEC008
         
      Case 4
         mLock.UnlockUI
         Unload Me
         Exit Sub
      Case 5 'Report
         Set frm = New frmDOHSEC009
      Case 6
         Set frm = New frmDOHSEC010
   End Select
   
   If Not (frm Is Nothing) Then
      Call OpenFormChild(frm)
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMain_Click")
   mLock.UnlockUI
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub cmdMain_MouseEnter(Index As Integer, ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
'On Error GoTo ErrHandle
'   Select Case Index
'      Case 0
'        cmdMain(Index).Picture = LoadResPicture("ORG_ORG_E", vbResBitmap)
'
'      Case 1
'         cmdMain(Index).Picture = LoadResPicture("ORG_USER_E", vbResBitmap)
'
'      Case 2
'         cmdMain(Index).Picture = LoadResPicture("ORG_PROVINCE_E", vbResBitmap)
'
'      Case 3
'         cmdMain(Index).Picture = LoadResPicture("ORG_COMMON_E", vbResBitmap)
'
'      Case 4
'         cmdMain(Index).Picture = LoadResPicture("EXIT_PIC_E", vbResBitmap)
'
'   End Select
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cmdMain_MouseEnter")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'
'
'Private Sub cmdMain_MouseExit(Index As Integer, ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
'On Error GoTo ErrHandle
'   Select Case Index
'      Case 0
'         cmdMain(Index).Picture = LoadResPicture("ORG_ORG_I", vbResBitmap)
'
'      Case 1
'         cmdMain(Index).Picture = LoadResPicture("ORG_USER_I", vbResBitmap)
'
'      Case 2
'         cmdMain(Index).Picture = LoadResPicture("ORG_PROVINCE_I", vbResBitmap)
'
'      Case 3
'         cmdMain(Index).Picture = LoadResPicture("ORG_COMMON_I", vbResBitmap)
'
'      Case 4
'         cmdMain(Index).Picture = LoadResPicture("EXIT_PIC_I", vbResBitmap)
'   End Select
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cmdMain_MouseExit")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub



Private Sub Form_Activate()
On Error GoTo ErrHandle
Static f As Integer
   If f = 0 Then
      f = 1
      txtUser.SetFocus
   End If
   fraMain.BackColor = Me.BackColor
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   Err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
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

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo ErrHandle

   If (UnloadMode = vbFormCode) And m_isLogin Then
      If ShowMsg(MSG_ORG_ERR_0046, vbQuestion + vbOKCancel) = vbCancel Then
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

Private Sub Form_Load()
On Error GoTo ErrHandle
Dim s As String
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   Call Theme_SetForm(Me)
   mLock.LockUI
   
   If gRuntime Then
      Set m_ShellHook = modShellHook.ShellHookEvent
   End If
   
   'Load Resource
'   cmdMain(0).Picture = LoadResPicture("ORG_ORG_I", vbResBitmap)
'   cmdMain(0).PictureDisabled = LoadResPicture("ORG_ORG_D", vbResBitmap)
'   cmdMain(1).Picture = LoadResPicture("ORG_USER_I", vbResBitmap)
'   cmdMain(1).PictureDisabled = LoadResPicture("ORG_USER_D", vbResBitmap)
'   cmdMain(2).Picture = LoadResPicture("ORG_PROVINCE_I", vbResBitmap)
'   cmdMain(2).PictureDisabled = LoadResPicture("ORG_PROVINCE_D", vbResBitmap)
'   cmdMain(3).Picture = LoadResPicture("ORG_COMMON_I", vbResBitmap)
'   cmdMain(3).PictureDisabled = LoadResPicture("ORG_COMMON_D", vbResBitmap)
'   cmdMain(4).Picture = LoadResPicture("EXIT_PIC_I", vbResBitmap)
'   cmdMain(4).PictureDisabled = LoadResPicture("EXIT_PIC_D", vbResBitmap)
         
   Call SetTitleBar
''   picTitle.Picture = LoadResPicture("TITLE_BAR", vbResBitmap)
   picStatusbar.Picture = LoadResPicture("STATUS_BAR", vbResBitmap)
   picVerBar.Picture = LoadResPicture("VERTICLE_BAR", vbResBitmap)
   
   cmdHide.Picture = LoadResPicture("CMD_HIDE", vbResBitmap)
   WINDOW_ClipConner cmdHide.hWnd, 2, 1, 1
   cmdExit.Picture = LoadResPicture("CMD_CLOSE", vbResBitmap)
   WINDOW_ClipConner cmdExit.hWnd, 2, 1, 1
   
   txtUser.Text = g_UserInfo.UserName
   frmMain2.lblFormCaption = MAIN_SCREEN_CAPTION
   frmMain2.lblStatusbar(3).Caption = "เวอร์ชั่น : " & g_sAppVersion
   frmMain2.lblStatusbar(2).Caption = "หน้าจอ : " & Me.ObjCode
   
   s = modSysUtil.GetLocaleInfo(GetKeyboardLocaleID(), LOCALE_SISO639LANGNAME)
   frmMain2.lblStatusbar(4).Caption = UCase$(s)
   
   Form_ShowTaskIcon Me.hWnd
   
'   If g_SASC.ConState = csDisconnect Then
'      If g_SASC.Connect() Then
'         Dim s1 As String, ErrMsg As String
'         If GetCheckVersion(s1, ErrMsg) Then
'            lblBanner.Visible = True
'            lblBanner.Caption = "ประกาศ" & vbCrLf & vbTab & s1
'            cmdLogin.Enabled = True
'         Else
'            ShowMsg ErrMsg, vbInformation
'            mLock.UnlockUI
'            GoTo BEFORE_EXIT
'         End If
'      Else
'         ShowMsg g_SASC.ErrMsg, vbInformation
'      End If
'   End If

   mLock.UnlockUI
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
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


'Private Sub cmdHide_MouseEnter(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
'On Error GoTo ErrHandle
'   cmdHide.Picture = LoadResPicture("CMD_HIDE_PRESS", vbResBitmap)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cmdHide_MouseEnter")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'
'Private Sub cmdHide_MouseExit(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
'On Error GoTo ErrHandle
'   cmdHide.Picture = LoadResPicture("CMD_HIDE", vbResBitmap)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cmdHide_MouseExit")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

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


'Private Sub cmdExit_MouseEnter(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
'On Error GoTo ErrHandle
'   cmdExit.Picture = LoadResPicture("CMD_CLOSE_PRESS", vbResBitmap)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_MouseEnter")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'Private Sub cmdExit_MouseExit(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
'On Error GoTo ErrHandle
'   cmdExit.Picture = LoadResPicture("CMD_CLOSE", vbResBitmap)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_MouseExit")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub





Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next

   Set mLock = Nothing
   
   Set g_lkStatus = Nothing
   Set g_LkOrg = Nothing
   Set g_LkOrgLevel = Nothing
   Set g_LkOrgTask = Nothing
   Set g_LkOrgCenter = Nothing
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
   Set frmMain2 = Nothing
End Sub



Private Sub lblFormCaption_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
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


Private Sub picTitle_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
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
   
   frmMain2.lblStatusbar(1).Caption = Format(day(d), "00") & "/" & Format(month(d), "00") & "/" & (year(d) + 543) & " " & Format(Hour(d), "00") & ":" & Format(Minute(d), "00") & ":" & Format(Second(d), "00")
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
   Announce = g_SASC.GetValue("APP_MSG")
   'Announce  = g_SASC.GetValue("APP_MSG")
   If val(sData) = 0 Then '0 - Application is current version
      GetCheckVersion = True
      Msg = ""
   ElseIf val(sData) = 1 Then '1 - Applicaton is older version but allow to use.
      GetCheckVersion = True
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

Private Sub m_ShellHook_LanguageChange(ByVal LocID As Long)
   Dim s As String
   s = modSysUtil.GetLocaleInfo(LocID, LOCALE_SISO639LANGNAME)
   frmMain2.lblStatusbar(4).Caption = UCase$(s)
End Sub

Public Sub SetTitleBar()
On Error GoTo ErrHandle

   #If UAT_MODE = 1 Then
      picTitle.Picture = LoadResPicture(TITLE_BAR_UAT, vbResBitmap)
   #Else
      picTitle.Picture = LoadResPicture(TITLE_BAR, vbResBitmap)
   #End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTitleBar")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
