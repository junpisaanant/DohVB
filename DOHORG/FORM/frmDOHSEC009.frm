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
      TabIndex        =   10
      Top             =   0
      Width           =   11625
      Begin SmartUI.SUIFrame SUIFrame2 
         Height          =   1110
         Left            =   4635
         TabIndex        =   13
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
            Left            =   6390
            MaskColor       =   &H80000012&
            TabIndex        =   16
            Top             =   600
            WhatsThisHelpID =   2
            Width           =   330
         End
         Begin VB.CheckBox chkExport 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Export to File"
            Height          =   285
            Left            =   270
            TabIndex        =   4
            Top             =   270
            Width           =   2355
         End
         Begin SmartUI.SUITextCtrl txtFile 
            Height          =   345
            Left            =   150
            TabIndex        =   5
            Top             =   585
            Width           =   6240
            _ExtentX        =   11007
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
         TabIndex        =   6
         Tag             =   "0"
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
         TabIndex        =   7
         Top             =   7785
         WhatsThisHelpID =   1
         Width           =   1170
      End
      Begin SmartUI.SUIFrame fraCon 
         Height          =   1830
         Left            =   4635
         TabIndex        =   11
         Top             =   0
         Width           =   6900
         _ExtentX        =   12171
         _ExtentY        =   3228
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
            Height          =   1230
            Left            =   90
            TabIndex        =   14
            Top             =   360
            Visible         =   0   'False
            Width           =   6675
            Begin VB.ComboBox cboStatus 
               Height          =   315
               ItemData        =   "frmDOHSEC009.frx":0000
               Left            =   1395
               List            =   "frmDOHSEC009.frx":0002
               Style           =   2  'Dropdown List
               TabIndex        =   3
               Top             =   810
               Width           =   1320
            End
            Begin DOHORG.ucrLookupOrg usrOrg 
               Height          =   375
               Index           =   0
               Left            =   45
               TabIndex        =   1
               Top             =   45
               Width           =   6315
               _ExtentX        =   11139
               _ExtentY        =   661
               clr_bk          =   16777215
               caption         =   "หน่วยงาน :"
            End
            Begin DOHORG.ucrLookupOrg usrOrg 
               Height          =   375
               Index           =   1
               Left            =   45
               TabIndex        =   2
               Top             =   420
               Width           =   6315
               _ExtentX        =   11139
               _ExtentY        =   661
               clr_bk          =   16777215
               caption         =   "หน่วยงาน :"
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "สถานะ :"
               Height          =   345
               Left            =   45
               TabIndex        =   15
               Top             =   795
               Width           =   1320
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
      Begin MSComDlg.CommonDialog comDialog 
         Left            =   9870
         Top             =   7710
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
   End
   Begin VB.Frame fraPreview 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   8160
      Left            =   90
      TabIndex        =   12
      Top             =   0
      Visible         =   0   'False
      Width           =   11625
      Begin VB.CommandButton cmdPreview 
         Appearance      =   0  'Flat
         Caption         =   "เลือกใหม่"
         Height          =   360
         Left            =   10350
         MaskColor       =   &H80000012&
         TabIndex        =   9
         Top             =   7785
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin DOHORG.SVSP SVSP1 
         Height          =   7845
         Left            =   0
         TabIndex        =   8
         Top             =   -120
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   13838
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
Private Const OBJECT_CODE = "ORGR000"

Private mLock As clsLockUI
Private m_rep As Object
Private m_sRepPath  As String
'param
Private m_sORG_CODE(0 To 1) As String
Private m_sORG_SUBCODE(0 To 1) As String
Private m_sSTATUS As String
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
   If Not SASC_CallService("SEC_GetPermission", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   tvRep.Nodes.Clear
   Set nodex = tvRep.Nodes.Add(, , "root", "รายงาน")
   nodex.Bold = True
   nodex.Tag = ""
   For i = 0 To n - 1
      If val(g_SASC.GetValue("STATUS", i)) Then
         Set nodex = tvRep.Nodes.Add("root", tvwChild, g_SASC.GetValue("SERVICE_CODE", i), g_SASC.GetValue("SERVICE_NAME", i))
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
      Case "ORGR001"
         Set m_rep = New CORGR001
         m_rep.Param_Add "USER_ID", g_UserInfo.UserID
         m_rep.Param_Add "USER_NAME", g_UserInfo.UserName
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
         End If
         
      Case "ORGR002"
         Set m_rep = New CORGR002
         m_rep.Param_Add "USER_ID", g_UserInfo.UserID
         m_rep.Param_Add "USER_NAME", g_UserInfo.UserName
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
         End If
         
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



Private Function Validate_Param(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
   Validate_Param = False
   
   If Not usrOrg(0).isValidCode Then
      Set ctrl = usrOrg(0)
      ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0061, "   หน่วยงาน")
      Exit Function
   End If
   
   If Not usrOrg(1).isValidCode Then
      Set ctrl = usrOrg(1)
      ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0061, "หน่วยงาน")
      Exit Function
   End If
   
   m_sORG_CODE(0) = usrOrg(0).ORG_CODE
   m_sORG_CODE(1) = usrOrg(1).ORG_CODE
   If Len(m_sORG_CODE(1)) > 0 And Len(m_sORG_CODE(0)) = 0 Then
      ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0053, "รหัสหน่วยงาน")
      Set ctrl = usrOrg(0)
      Exit Function
   ElseIf Len(m_sORG_CODE(1)) = 0 Then
      m_sORG_CODE(1) = m_sORG_CODE(0)
   End If
   
   m_sORG_SUBCODE(0) = usrOrg(0).ORG_SUBCODE
   m_sORG_SUBCODE(1) = usrOrg(1).ORG_SUBCODE
   If Len(m_sORG_SUBCODE(1)) > 0 And Len(m_sORG_SUBCODE(0)) = 0 Then
      ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0053, "รหัสหน่วยงาน")
      Set ctrl = usrOrg(0)
      Exit Function
   ElseIf Len(m_sORG_SUBCODE(1)) = 0 Then
      m_sORG_SUBCODE(1) = m_sORG_SUBCODE(0)
   End If
   If m_sORG_CODE(0) & m_sORG_SUBCODE(0) > m_sORG_CODE(1) & m_sORG_SUBCODE(1) Then
      ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0066, "หน่วยงาน")
      Set ctrl = usrOrg(0)
      Exit Function
   End If
   
   If cboStatus.Visible Then
      If cboStatus.ListIndex = -1 Then
         m_sSTATUS = ""
      ElseIf cboStatus.ListIndex = 0 Then
         m_sSTATUS = CODE_STATUS_E
      Else
         m_sSTATUS = CODE_STATUS_D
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

