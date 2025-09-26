VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmDOHSEC009 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "รายงาน"
   ClientHeight    =   8175
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   8175
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraParam 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   8160
      Left            =   90
      TabIndex        =   6
      Top             =   0
      Width           =   11625
      Begin MSComDlg.CommonDialog comDialog 
         Left            =   9750
         Top             =   7740
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin SmartUI.SUIFrame SUIFrame2 
         Height          =   1110
         Left            =   4635
         TabIndex        =   9
         Top             =   6525
         Width           =   6900
         _ExtentX        =   12171
         _ExtentY        =   1958
         enabled         =   -1  'True
         borderstyle     =   1
         caption         =   " Export File "
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captioncolor    =   8421504
         bordercolor1    =   8421504
         bordercolor2    =   14737632
         bordercolor3    =   8421504
         backcolor       =   -2147483633
         backstyle       =   1
         Begin VB.CommandButton cmdSelectFile 
            Appearance      =   0  'Flat
            Caption         =   "..."
            Height          =   315
            Left            =   6360
            MaskColor       =   &H80000012&
            TabIndex        =   21
            Top             =   600
            WhatsThisHelpID =   2
            Width           =   330
         End
         Begin VB.CheckBox chkExport 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Export to File"
            Height          =   285
            Left            =   270
            TabIndex        =   1
            Top             =   270
            Width           =   2355
         End
         Begin SmartUI.SUITextCtrl txtFile 
            Height          =   345
            Left            =   270
            TabIndex        =   2
            Top             =   585
            Width           =   6090
            _ExtentX        =   10742
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "0"
            inputstyle      =   "1"
            passwordchar    =   ""
            BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            captionwidth    =   "1000"
            caption         =   "ชื่อไฟล์ :"
            captioncolor    =   -2147483640
            backcolor       =   -2147483633
            BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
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
      Begin VB.CommandButton cmdTaskbar 
         Appearance      =   0  'Flat
         Caption         =   "ตัวอย่างก่อนพิมพ์"
         Height          =   360
         Index           =   0
         Left            =   135
         MaskColor       =   &H80000012&
         TabIndex        =   3
         Top             =   7785
         WhatsThisHelpID =   2
         Width           =   1530
      End
      Begin VB.CommandButton cmdTaskbar 
         Appearance      =   0  'Flat
         Caption         =   "หน้าหลัก"
         Height          =   360
         Index           =   1
         Left            =   10365
         MaskColor       =   &H80000012&
         TabIndex        =   4
         Top             =   7785
         WhatsThisHelpID =   1
         Width           =   1170
      End
      Begin SmartUI.SUIFrame fraCon 
         Height          =   3180
         Left            =   4635
         TabIndex        =   7
         Top             =   0
         Width           =   6900
         _ExtentX        =   12171
         _ExtentY        =   5609
         enabled         =   -1  'True
         borderstyle     =   1
         caption         =   " เงื่อนไข "
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captioncolor    =   8421504
         bordercolor1    =   8421504
         bordercolor2    =   14737632
         bordercolor3    =   8421504
         backcolor       =   -2147483633
         backstyle       =   1
         Begin VB.Frame fraCond 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            ClipControls    =   0   'False
            Height          =   2220
            Left            =   675
            TabIndex        =   10
            Top             =   315
            Visible         =   0   'False
            Width           =   5865
            Begin VB.CommandButton cmdUser 
               Appearance      =   0  'Flat
               Caption         =   "..."
               Height          =   345
               Left            =   4695
               MaskColor       =   &H80000012&
               TabIndex        =   19
               Top             =   1665
               Visible         =   0   'False
               WhatsThisHelpID =   2
               Width           =   360
            End
            Begin VB.ComboBox cboStatus 
               Height          =   315
               Left            =   1215
               Style           =   2  'Dropdown List
               TabIndex        =   16
               Top             =   1395
               Visible         =   0   'False
               Width           =   1410
            End
            Begin DOHSEC.ucrLookupOrg usrOrg 
               Height          =   375
               Index           =   0
               Left            =   -135
               TabIndex        =   13
               Top             =   675
               Visible         =   0   'False
               Width           =   5955
               _ExtentX        =   10504
               _ExtentY        =   661
               clr_bk          =   16777215
               caption         =   "จากหน่วยงาน :"
            End
            Begin VB.ComboBox cboGroup 
               Height          =   315
               Left            =   1215
               Style           =   2  'Dropdown List
               TabIndex        =   12
               Top             =   360
               Visible         =   0   'False
               Width           =   3705
            End
            Begin DOHSEC.ucrLookupOrg usrOrg 
               Height          =   375
               Index           =   1
               Left            =   -135
               TabIndex        =   14
               Top             =   1050
               Visible         =   0   'False
               Width           =   5955
               _ExtentX        =   10504
               _ExtentY        =   661
               clr_bk          =   16777215
               caption         =   "ถึง :"
            End
            Begin DOHSEC.ucrLookupApp usrApp 
               Height          =   375
               Left            =   -135
               TabIndex        =   18
               Top             =   0
               Visible         =   0   'False
               Width           =   5955
               _ExtentX        =   10504
               _ExtentY        =   661
               clr_bk          =   16777215
               caption         =   "ชื่อระบบงาน :"
            End
            Begin SmartUI.SUITextCtrl txtUser 
               Height          =   345
               Left            =   -45
               TabIndex        =   20
               Top             =   1665
               Visible         =   0   'False
               Width           =   4740
               _ExtentX        =   8361
               _ExtentY        =   609
               enabled         =   "True"
               maxlength       =   "250"
               inputstyle      =   "1"
               passwordchar    =   ""
               BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               captionwidth    =   "1200"
               caption         =   "ผู้ใช้ :"
               captioncolor    =   -2147483640
               backcolor       =   -2147483633
               BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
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
               locked          =   -1  'True
               appearance      =   0
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               Caption         =   "สถานะ :"
               Height          =   255
               Index           =   1
               Left            =   0
               TabIndex        =   15
               Top             =   1425
               Visible         =   0   'False
               Width           =   1200
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               Caption         =   "ชื่อกลุ่มผู้ใช้ :"
               Height          =   255
               Index           =   0
               Left            =   0
               TabIndex        =   11
               Top             =   390
               Visible         =   0   'False
               Width           =   1200
            End
         End
      End
      Begin MSComctlLib.TreeView tvRep 
         Height          =   7590
         Left            =   165
         TabIndex        =   0
         Top             =   90
         Width           =   4335
         _ExtentX        =   7646
         _ExtentY        =   13388
         _Version        =   393217
         HideSelection   =   0   'False
         LabelEdit       =   1
         LineStyle       =   1
         Style           =   7
         Appearance      =   1
      End
   End
   Begin VB.Frame fraPreview 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   8160
      Left            =   90
      TabIndex        =   8
      Top             =   0
      Visible         =   0   'False
      Width           =   11625
      Begin DOHSEC.SVSP SVSP1 
         Height          =   7845
         Left            =   0
         TabIndex        =   17
         Top             =   -120
         Width           =   11490
         _ExtentX        =   20267
         _ExtentY        =   13838
      End
      Begin VB.CommandButton cmdPreview 
         Appearance      =   0  'Flat
         Caption         =   "เลือกใหม่"
         Height          =   360
         Left            =   10350
         MaskColor       =   &H80000012&
         TabIndex        =   5
         Top             =   7785
         WhatsThisHelpID =   2
         Width           =   1170
      End
   End
End
Attribute VB_Name = "frmDOHSEC009"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private Const MODULE_NAME = "frmDOHSEC009"
Private Const OBJECT_CODE = "SECR000"
Private Const LINE_HEIGHT& = 375
Private Const CN_APP_ID& = 0
Private Const CN_GROUP_ID& = 1
Private Const CN_DOH_ORG_1& = 2
Private Const CN_DOH_ORG_2& = 3
Private Const CN_STATUS& = 4
Private Const CN_USER_ID& = 5
Private Const CN_COL_COUNT& = 6

Private mLock As clsLockUI
Private m_rep As Object
Private m_sRepPath  As String

'param
Private m_lTop As String
Private m_sAPP_ID As String
Private m_sORG_CODE(0 To 1) As String
Private m_sORG_SUBCODE(0 To 1) As String
Private m_sGROUP_ID As String
Private m_sSTATUS  As String
Private m_sUSER_ID As String
Private m_Require(0 To CN_COL_COUNT - 1) As Boolean



Private Function Assign_Permission(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   Dim nodex As MSComctlLib.Node
   
   Assign_Permission = False
         
   'Prepair service input
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", g_UserInfo.AppID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", g_UserInfo.AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_CODE", OBJECT_CODE, ErrMsg) Then Exit Function
   
   'Call service
   'If Not SASC_CallService("SEC_GetPermission", ErrMsg, g_lTOSearch) Then Exit Function
   '#28/12/2004 OPAS
   Dim Service As String
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
      If Not SASC_AddValue("APP_ID", g_UserInfo.AppID, ErrMsg) Then Exit Function
      If Not SASC_AddValue("APP_CODE", g_UserInfo.AppCode, ErrMsg) Then Exit Function
      Service = "SEC_GetPermission"
   Else
      Service = "SEC_GetAdminPerm"
   End If
   If Not SASC_AddValue("OBJ_CODE", OBJECT_CODE, ErrMsg) Then Exit Function
   If Not SASC_CallService(Service, ErrMsg, g_lTOSearch) Then Exit Function
   
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   tvRep.Nodes.Clear
   Set nodex = tvRep.Nodes.Add(, , "root", "รายงาน")
   nodex.Bold = True
   nodex.Tag = ""
   For i = 0 To n - 1
      If val(g_SASC.GetValue("STATUS", i)) Then
         Set nodex = tvRep.Nodes.Add("root", tvwChild, g_SASC.GetValue("SERVICE_CODE", i), g_SASC.GetValue("SERVICE_NAME", i))
         Debug.Print g_SASC.GetValue("SERVICE_NAME", i)
         nodex.Tag = g_SASC.GetValue("SERVICE_CODE", i)
         nodex.EnsureVisible
      End If
   Next i
   
   Assign_Permission = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Assign_Permission")
   Err.Raise gErrhandler.LastErrNo, "Assign_Permission", gErrhandler.LastErrMsg
End Function



Private Function GenReport(ByVal RepCode As String, ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
      
   GenReport = False
   If Not Validate_Param(ErrMsg, ctrl) Then Exit Function
   Set m_rep = Nothing
   Select Case RepCode
      Case "SECR001"
         Set m_rep = New CSECR001
         m_rep.Param_Add "USER_ID", g_UserInfo.UserID
         m_rep.Param_Add "USER_NAME", g_UserInfo.UserName
         m_rep.Param_Add "APP_ID", m_sAPP_ID
         m_rep.Param_Add "APP_NAME", usrApp.APP_NAME
         If Len(m_sGROUP_ID) > 0 Then
            m_rep.Param_Add "GROUP_ID", m_sGROUP_ID
            m_rep.Param_Add "GROUP_NAME", cboGroup.Text
         End If
             
      Case "SECR002"
         Set m_rep = New CSECR002
         m_rep.Param_Add "USER_ID", g_UserInfo.UserID
         m_rep.Param_Add "USER_NAME", g_UserInfo.UserName
         m_rep.Param_Add "APP_ID", m_sAPP_ID
         m_rep.Param_Add "APP_NAME", usrApp.APP_NAME
         If Len(m_sGROUP_ID) > 0 Then
            m_rep.Param_Add "GROUP_ID", m_sGROUP_ID
            m_rep.Param_Add "GROUP_NAME", cboGroup.Text
         End If
         If Len(m_sORG_CODE(0)) > 0 Then
            m_rep.Param_Add "ORG_CODE1", m_sORG_CODE(0)
            m_rep.Param_Add "ORG_CODE2", m_sORG_CODE(1)
         End If
         If Len(m_sORG_SUBCODE(0)) > 0 Then
            m_rep.Param_Add "ORG_SUBCODE1", m_sORG_SUBCODE(0)
            m_rep.Param_Add "ORG_SUBCODE2", m_sORG_SUBCODE(1)
         End If
         If Len(m_sSTATUS) > 0 Then
            m_rep.Param_Add "STATUS", m_sSTATUS
            m_rep.Param_Add "STATUS_NAME", cboStatus.Text
         End If
         
      Case "SECR003"
         Set m_rep = New CSECR003
         m_rep.Param_Add "USER_ID", g_UserInfo.UserID
         m_rep.Param_Add "USER_NAME", g_UserInfo.UserName
         m_rep.Param_Add "APP_ID", m_sAPP_ID
         m_rep.Param_Add "APP_NAME", usrApp.APP_NAME
         m_rep.Param_Add "PERM_USER_ID", m_sUSER_ID
         m_rep.Param_Add "PERM_USER_NAME", txtUser.Text
   End Select
   
   Set m_rep.VSPrinter = SVSP1.VSPObject
   If chkExport.Value Then
      m_rep.ExportFileName = txtFile.Text
   End If
   If Not m_rep.CreateReport Then
      ErrMsg = m_rep.ErrMsg
      Exit Function
   End If
      
   GenReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GenReport")
   Err.Raise gErrhandler.LastErrNo, "GenReport", gErrhandler.LastErrMsg
End Function

Public Property Get ObjCode()
On Error GoTo ErrHandle
   ObjCode = OBJECT_CODE
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property



Private Sub Param_AddApp(ByVal isRequire As Boolean)
   usrApp.Top = m_lTop
   usrApp.Visible = True
   m_lTop = m_lTop + LINE_HEIGHT
   m_Require(CN_APP_ID) = isRequire
   usrApp.CaptionColor = IIf(isRequire, vbBlue, vbBlack)
End Sub

Private Sub Param_AddUser(ByVal isRequire As Boolean)
   txtUser.Top = m_lTop
   cmdUser.Top = m_lTop
   txtUser.Visible = True
   cmdUser.Visible = True
   m_lTop = m_lTop + LINE_HEIGHT
   m_Require(CN_USER_ID) = isRequire
   txtUser.CaptionColor = IIf(isRequire, vbBlue, vbBlack)
End Sub


Private Sub Param_AddGroup(ByVal isRequire As Boolean)
   Label1(0).Top = m_lTop
   cboGroup.Top = m_lTop
   Label1(0).Visible = True
   cboGroup.Visible = True
   m_lTop = m_lTop + LINE_HEIGHT
   m_Require(CN_GROUP_ID) = isRequire
   Label1(0).ForeColor = IIf(isRequire, vbBlue, vbBlack)
End Sub

Private Sub Param_AddOrg(ByVal Index As Long, ByVal isRequire As Boolean)
   usrOrg(Index).Top = m_lTop
   usrOrg(Index).Visible = True
   m_lTop = m_lTop + LINE_HEIGHT
   If Index = 0 Then
      m_Require(CN_DOH_ORG_1) = isRequire
   Else
      m_Require(CN_DOH_ORG_1) = isRequire
   End If
   usrOrg(Index).CaptionColor = IIf(isRequire, vbBlue, vbBlack)
End Sub


Private Sub Param_AddStatus(ByVal isRequire As Boolean)
   Label1(1).Top = m_lTop
   cboStatus.Top = m_lTop
   Label1(1).Visible = True
   cboStatus.Visible = True
   m_lTop = m_lTop + LINE_HEIGHT
   m_Require(CN_STATUS) = isRequire
   Label1(1).ForeColor = IIf(isRequire, vbBlue, vbBlack)
End Sub


Private Sub Param_RemoveAll()
On Error GoTo ErrHandle
   usrApp.Visible = False
   usrApp.Clear
   
   Label1(0).Visible = False
   cboGroup.Visible = False
   cboGroup.Clear
   
   usrOrg(0).Visible = False
   usrOrg(0).Clear
   usrOrg(1).Visible = False
   usrOrg(1).Clear
   
   Label1(1).Visible = False
   cboStatus.Visible = False
   cboStatus.ListIndex = -1
   
   txtUser.Visible = False
   txtUser.Text = ""
   m_sUSER_ID = ""
   cmdUser.Visible = False
   
   m_lTop = 500
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Param_RemoveAll")
   Err.Raise gErrhandler.LastErrNo, "Param_RemoveAll", gErrhandler.LastErrMsg
End Sub

Private Sub Param_Resize()
   fraCon.Height = m_lTop + 1000
   fraCond.Height = m_lTop + 500
End Sub

Private Function Validate_Param(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
   Validate_Param = False
   'APP_ID
   If usrApp.Visible Then
      If Not usrApp.isValidCode Then
         ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0035, "ระบบงาน")
         Set ctrl = usrApp
         Exit Function
      End If
      
      m_sAPP_ID = usrApp.APP_ID
      If Len(m_sAPP_ID) = 0 Then
         ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0034, "ระบบงาน")
         Set ctrl = usrApp
         Exit Function
      End If
   End If
   
   'GroupID
   If cboGroup.Visible Then
      If cboGroup.ListIndex < 0 Then
         m_sGROUP_ID = ""
      Else
         m_sGROUP_ID = cboGroup.ItemData(cboGroup.ListIndex)
      End If
      If Len(m_sGROUP_ID) = 0 And m_Require(CN_GROUP_ID) Then
         ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0034, "กลุ่มผู้ใช้")
         Set ctrl = usrApp
         Exit Function
      End If
   End If
   
   'ORG_ID(0)
   If usrOrg(0).Visible Then
      If Not usrOrg(0).isValidCode Then
         ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0035, "หน่วยงาน")
         Set ctrl = usrOrg(0)
         Exit Function
      End If
      
      m_sORG_CODE(0) = usrOrg(0).ORG_CODE
      m_sORG_SUBCODE(0) = usrOrg(0).ORG_SUBCODE
      
      If Len(usrOrg(0).ORG_ID) = 0 And m_Require(CN_DOH_ORG_1) Then
         ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0034, "หน่วยงาน")
         Set ctrl = usrOrg(0)
         Exit Function
      End If
   End If
   
   'ORG_ID(1)
   If usrOrg(1).Visible Then
      If Not usrOrg(1).isValidCode Then
         ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0035, "หน่วยงาน")
         Set ctrl = usrOrg(1)
         Exit Function
      End If
      
      m_sORG_CODE(1) = usrOrg(1).ORG_CODE
      m_sORG_SUBCODE(1) = usrOrg(1).ORG_SUBCODE
      
      If Len(m_sORG_CODE(1)) = 0 Then
         m_sORG_CODE(1) = m_sORG_CODE(0)
         m_sORG_SUBCODE(1) = m_sORG_SUBCODE(0)
      ElseIf Len(usrOrg(1).ORG_ID) > 0 And Len(m_sORG_CODE(0)) = 0 Then
         ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0034, "หน่วยงาน")
         Set ctrl = usrOrg(0)
         Exit Function
      End If
      If m_sORG_CODE(0) & m_sORG_SUBCODE(0) > m_sORG_CODE(1) & m_sORG_SUBCODE(1) Then
         ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0037, "หน่วยงาน")
         Set ctrl = usrOrg(0)
         Exit Function
      End If
   End If
   
   'STATUS
   If cboStatus.Visible Then
      If cboStatus.ListIndex = -1 Then
         m_sSTATUS = ""
      ElseIf cboStatus.ListIndex = 0 Then
         m_sSTATUS = CODE_STATUS_E
      Else
         m_sSTATUS = CODE_STATUS_D
      End If
      If Len(m_sSTATUS) = 0 And m_Require(CN_STATUS) Then
         ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0034, "สถานะ")
         Set ctrl = cboStatus
         Exit Function
      End If
   End If
   
   'USER_ID
   If txtUser.Visible Then
      If Len(m_sUSER_ID) = 0 And m_Require(CN_USER_ID) Then
         ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0034, "ผู้ใช้")
         Set ctrl = cmdUser
         Exit Function
      End If
   End If
   
   Validate_Param = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Param")
   Err.Raise gErrhandler.LastErrNo, "Validate_Param", gErrhandler.LastErrMsg
End Function


Private Sub chkExport_Click()
On Error GoTo ErrHandle

Dim Value As Boolean
   
   Value = False
   
   If val(chkExport) <> 0 Then Value = True
   
   txtFile.Enabled = Value
   cmdSelectFile.Enabled = Value

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkExport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPreview_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   fraPreview.Visible = False
   fraParam.Visible = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPreview_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelectFile_Click()
On Error GoTo ErrHandle
   Dim FileName As String
   Call SelectFileDialog(comDialog, FileName)
   txtFile.Text = FileName
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelectFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdTaskbar_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim s As String
   Dim ctrl As Control
   Dim nodex As MSComctlLib.Node
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case Index
      Case 0
         Set nodex = tvRep.SelectedItem
         If nodex Is Nothing Then
            ShowMsg "กรุณาเลือกรายงาน", vbInformation
         ElseIf Len(nodex.Tag) = 0 Then
            ShowMsg "กรุณาเลือกรายงาน", vbInformation
         Else
            If GenReport(nodex.Tag, s, ctrl) Then
               fraParam.Visible = False
               fraPreview.Visible = True
            Else
               ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
               If Not ctrl Is Nothing Then
                  mLock.UnlockUI
                  ctrl.SetFocus
               End If
            End If
         End If
      Case 1
         Unload Me
         Exit Sub
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTaskbar_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdUser_Click()
On Error GoTo ErrHandle
   Dim frm As frmUserList
   Dim s As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set frm = New frmUserList
   frm.Mode = 2
   frm.Show vbModal
   If frm.RetVal = ev_RET_OK Then
      m_sUSER_ID = frm.UserID(0)
      txtUser.Text = frm.UserName(0)
   End If
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUser_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim s As String
   Dim i As Long
   
   Set mLock = New clsLockUI
   mLock.Init Me
   m_sRepPath = App.path & "\Report"
   If Len(Dir(m_sRepPath, vbDirectory)) = 0 Then
      MkDir m_sRepPath
   End If
   Param_RemoveAll
   Theme_SetForm Me
      
   'Status
   cboStatus.Clear
   For i = 0 To g_lkStatus.Count - 1
      cboStatus.AddItem g_lkStatus.ValueEx(i, "DESC")
      cboStatus.ItemData(cboStatus.NewIndex) = i
   Next i
   
   If Not Assign_Permission(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   txtFile.Enabled = False
   cmdSelectFile.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   RestoreStatus
   Set frmDOHSEC009 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub







Private Sub tvRep_NodeClick(ByVal Node As MSComctlLib.Node)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Len(Node.Tag) > 0 Then
      txtFile.Text = m_sRepPath & "\" & Node.Tag & ".csv"
      fraCond.Visible = True
      Param_RemoveAll
      Select Case Node.Tag
         Case "SECR001" 'รายงานสิทธิ์การใช้งานระดับกลุ่ม
            Param_AddApp True
            Param_AddGroup False
            
         Case "SECR002" 'รายงานรายชื่อผู้ใช้ในกลุ่ม
            Param_AddApp True
            Param_AddGroup False
            Param_AddOrg 0, False
            Param_AddOrg 1, False
            Param_AddStatus False
            
         Case "SECR003" 'รายงานสิทธิ์การใช้งานระดับผู้ใช
            Param_AddApp True
            Param_AddUser True
            
      End Select
      Param_Resize
   Else
      txtFile.Text = ""
      fraCond.Visible = False
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tvRep_NodeClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub usrApp_CodeChange()
On Error GoTo ErrHandle
   Dim s As String
      
   If cboGroup.Visible = False Then Exit Sub
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Len(usrApp.APP_ID) > 0 Then
      m_sAPP_ID = usrApp.APP_ID
      If Not SEC_LstGroup(m_sAPP_ID, s) Then
         ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
      End If

   Else
      cboGroup.Clear
   End If
      
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "usrApp_CodeChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function SEC_LstGroup(ByVal AppID As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim n As Long, i As Long


   SEC_LstGroup = False

   cboGroup.Clear
   'Input Param
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", AppID, ErrMsg) Then Exit Function
   
   'Call service
   If Not SASC_CallService("SEC_LstGroup", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      cboGroup.AddItem g_SASC.GetValue("GROUP_NAME", i)
      cboGroup.ItemData(cboGroup.NewIndex) = g_SASC.GetValue("GROUP_ID", i)
   Next i
   
   SEC_LstGroup = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstGroup")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstGroup", gErrhandler.LastErrMsg
End Function
