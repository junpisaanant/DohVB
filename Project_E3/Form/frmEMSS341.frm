VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS341 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9360
   ClientLeft      =   1290
   ClientTop       =   1950
   ClientWidth     =   13590
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9360
   ScaleWidth      =   13590
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "เงื่อนไขการออกรายงาน"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   0
      Left            =   3510
      TabIndex        =   13
      Top             =   3690
      Width           =   4965
      Begin EMS.SmartTextBox txtYear_501 
         Height          =   315
         Left            =   1440
         TabIndex        =   1
         Top             =   780
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.CommandButton cmdEq_Type 
         Caption         =   "..."
         Height          =   330
         Index           =   0
         Left            =   2160
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin VB.CommandButton cmdEq_Type 
         Caption         =   "..."
         Height          =   330
         Index           =   1
         Left            =   2160
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1770
         Width           =   375
      End
      Begin EMS.SmartTextBox txtDescEq_Type_501 
         Height          =   315
         Index           =   0
         Left            =   2640
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   1245
         Width           =   2235
         _ExtentX        =   3942
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtEq_Type_501 
         Height          =   315
         Index           =   0
         Left            =   1440
         TabIndex        =   2
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtDescEq_Type_501 
         Height          =   315
         Index           =   1
         Left            =   2640
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   1800
         Width           =   2235
         _ExtentX        =   3942
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtEq_Type_501 
         Height          =   315
         Index           =   1
         Left            =   1440
         TabIndex        =   3
         Top             =   1770
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label4 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   90
         TabIndex        =   20
         Top             =   810
         Width           =   1320
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
         Height          =   405
         Left            =   120
         TabIndex        =   19
         Top             =   1200
         Width           =   1290
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   150
         TabIndex        =   18
         Top             =   1815
         Width           =   1215
      End
   End
   Begin VB.Frame fraPrint 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   645
      Left            =   6300
      TabIndex        =   12
      Top             =   6435
      Width           =   5175
      Begin VB.CommandButton cmdEnd 
         Caption         =   "กลับเมนูก่อนหน้า"
         Height          =   375
         Left            =   3720
         TabIndex        =   5
         Top             =   120
         Width           =   1410
      End
      Begin VB.CommandButton CmdPrint 
         Caption         =   "ตัวอย่างก่อนพิมพ์"
         Height          =   375
         Left            =   1920
         TabIndex        =   4
         Top             =   120
         Width           =   1590
      End
   End
   Begin VB.Frame fraFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   645
      Left            =   195
      TabIndex        =   9
      Top             =   6435
      Width           =   6105
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1215
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   180
         Width           =   4065
         _ExtentX        =   7170
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   135
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   225
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   5370
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   165
         Width           =   375
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รายงาน"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6450
      Left            =   180
      TabIndex        =   6
      Top             =   0
      Width           =   11295
      Begin MSComctlLib.TreeView TreeReport 
         Height          =   6075
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   10716
         _Version        =   393217
         LabelEdit       =   1
         Style           =   7
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทออกรายงาน"
         Height          =   6165
         Left            =   6210
         TabIndex        =   7
         Top             =   150
         Width           =   4995
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "frmEMSS341"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS341"
Private Const SCREEN_ID = "EMSS341"
Private Const TITLE_NAME = "รายงาน"

Private Const CONST_FRA_MAIN_TOP = 0
Private Const CONST_FRA_MAIN_LEFT = 180
Private Const CONST_FRA_MAIN_WIDTH = 11295
Private Const CONST_FRA_MAIN_HEIGHT = 6450

Private Const CONST_TREE_TOP = 240
Private Const CONST_TREE_LEFT = 120
Private Const CONST_TREE_WIDTH = 6015
Private Const CONST_TREE_HEIGHT = 6075

Private Const CONST_FRA_CONDITION_TOP = 150
Private Const CONST_FRA_CONDITION_LEFT = 6390
Private Const CONST_FRA_CONDITION_WIDTH = 4995
Private Const CONST_FRA_CONDITION_HEIGHT = 6165

Private Const CONST_FRA_FILE_TOP = 6435
Private Const CONST_FRA_FILE_LEFT = 195
Private Const CONST_FRA_FILE_WIDTH = 6105
Private Const CONST_FRA_FILE_HEIGHT = 645

Private Const CONST_FRA_PRINT_TOP = 6435
Private Const CONST_FRA_PRINT_LEFT = 6300
Private Const CONST_FRA_PRINT_WIDTH = 5175
Private Const CONST_FRA_PRINT_HEIGHT = 645

Private mClsReport As clsReport
Private Const FilterPic = "Text (*.txt)|*.txt"
Private COUNT_REP   As Long


Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If chkToFile.Value = CHK_TRUE Then
   cmdToFile.Enabled = True
   txtToFile.Text = gAppPathReport & TreeReport.SelectedItem.Key & ".txt"
Else
   cmdToFile.Enabled = False
   txtToFile.Text = ""
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

    Unload Me
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpMachineType(txtTypeCode As SmartTextBox, txtDescType As SmartTextBox)
On Error GoTo ErrHandle

Dim Frm As frmEMSS814 'ค้นรหัสประเภท
Set Frm = New frmEMSS814
Frm.gCase = gConstCaseTYPE_MACHINE
Frm.gSCREEN_ID = "EMSS814"
Frm.gTITLE_NAME = "ค้นหารหัสประเภทเครื่องจักรกล"
Load Frm
If Frm.gLoadForm Then
   Frm.Show vbModal
   If Frm.gConfirm Then
      txtTypeCode.Text = Frm.gEQ_TYPE_CODE
      txtDescType.Text = Frm.gEQ_TYPE_NAME
   End If
End If
Unload Frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
End Sub


Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, txtDesc As SmartTextBox)
On Error GoTo ErrHandle
Dim Frm As frmEMSS815
Dim sOrgCode As String
Set Frm = New frmEMSS815

Frm.gService_Type = gUser.Org_Level
Frm.gService_Option = gOrgIntType.Internal
Frm.gWITH_IN_ORG_LOGIN = FLAG_N
Frm.gINCLUDE_SUB_ORG = FLAG_Y
Frm.gAMPHUR_LEVEL = FLAG_N
Frm.gCase = gConstCaseE8
Frm.gSTATUS = FLAG_Y
Frm.gSCREEN_ID = "EMSS815"
Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
Frm.Show vbModal
If Not Frm.SelectCancel Then
   sOrgCode = Frm.gOrg_Code
   sOrgCode = sOrgCode & "-" & Frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.Tag = Frm.gOrg_ID
   txtDesc.Text = Frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.Enabled Then mskAd.SetFocus
End If

Unload Frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim errcode As Long

   If Not Validate_Data Then GoTo BEFORE_EXIT
   Call AddParameter
   
'#############  Load Form Preview ################
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   If chkToFile.Value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

'############# Preview Report ################
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub AddParameter()
On Error GoTo ErrHandle
Dim sDateTime As String

sDateTime = GetServerUserDate(True)

   Select Case TreeReport.SelectedItem.Key
      Case "EMSR301"
         
      Case "EMSR302"
         
      Case "EMSR501"
      
         Set mClsReport = New clsRptEMSR501
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_501.Text), "BUDGET_YEAR")
         Call mClsReport.AddParam(Trim$(txtEq_Type_501(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEq_Type_501(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type_501(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type_501(1).Text), "EQ_TYPE_NAME_TO")
         
   End Select



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddParameter")
   err.Raise gErrhandler.LastErrNo, "AddParameter", gErrhandler.LastErrMsg
End Sub


Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle


Validate_Data = False

   Select Case TreeReport.SelectedItem.Key
      Case "EMSR301"
         
      Case "EMSR302"
         
      Case "EMSR501"
         If Not Validate_EMS501 Then GoTo BEFORE_EXIT
   End Select

If chkToFile.Value Then
   If Trim$(txtToFile.Text) = "" Then
     Call MsgBox("กรุณาเลือกหรือสร้างชื่อ File ที่จะบันทึก", vbExclamation, MSG_TITLE_EXCLAMATION)
     If cmdToFile.Enabled Then cmdToFile.SetFocus
     GoTo BEFORE_EXIT
   End If
End If

Validate_Data = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS501() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String

Validate_EMS501 = False

   If Not Validate_Year(txtYear_501, True, "ประจำปีงบประมาณ") Then
      mLock.UnlockUI
      If txtYear_501.Enabled Then txtYear_501.SetFocus
      GoTo BEFORE_EXIT
   End If

''############################## รหัสประเภทเครื่องจักรกล ########################################
   If Trim$(txtEq_Type_501(0).Text) = "" And Trim$(txtEq_Type_501(1).Text) = "" Then Validate_EMS501 = True: GoTo BEFORE_EXIT

   Index = 0   ' จาก
   If Index = 0 Then sMsg = "รหัสประเภทเครื่องจักรกลจาก" Else sMsg = "รหัสประเภทเครื่องจักรกลถึง"
   
   If Not Validate_EQ_Typecode(txtEq_Type_501(Index), txtDescEq_Type_501(Index), sMsg) Then
      mLock.UnlockUI
      If txtEq_Type_501(Index).Enabled Then txtEq_Type_501(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Index = 1  'ถึง
   If Index = 0 Then sMsg = "รหัสประเภทเครื่องจักรกลจาก" Else sMsg = "รหัสประเภทเครื่องจักรกลถึง"
   
   If Trim$(txtEq_Type_501(Index).Text) = "" Then
      txtEq_Type_501(Index).Text = txtEq_Type_501(0).Text   ' set  รหัสประเภทเครื่องจักรกล จาก ให้ ถึง
      txtDescEq_Type_501(Index).Text = txtDescEq_Type_501(0).Text
      GoTo STEP_OUT_EQ_TYPE
   End If
   
   If Not Validate_EQ_Typecode(txtEq_Type_501(Index), txtDescEq_Type_501(Index), sMsg) Then
      mLock.UnlockUI
      If txtEq_Type_501(Index).Enabled Then txtEq_Type_501(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
STEP_OUT_EQ_TYPE:
   
   If val(Replace(Replace(txtEq_Type_501(0).Text, "-", ""), "_", "")) > val(Replace(Replace(txtEq_Type_501(1).Text, "-", ""), "_", "")) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องรหัสประเภทเครื่องจักรกล จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEq_Type_501(0).Enabled Then txtEq_Type_501(0).SetFocus
      GoTo BEFORE_EXIT
   End If


Validate_EMS501 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS501")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS501", gErrhandler.LastErrMsg
End Function


Private Function Validate_OrgCode(MskOrg As MaskEdBox, txtDesc_Org As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String

Validate_OrgCode = False

   If Not isRequire Then
     If MskOrg.Text = gConstOrgAddressFormat Then
         Validate_OrgCode = True
         GoTo BEFORE_EXIT
     End If
   End If
   
   If MskOrg.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskOrg.Text, sOrgCode, sOrgSubCode)
      MskOrg.Text = sOrgCode & "-" & sOrgSubCode
   End If
   
   If Not Validate_MskOrgAddress(MskOrg, True, pCation) Then
      mLock.UnlockUI
      If MskOrg.Enabled Then MskOrg.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_ID(MskOrg, pCation, txtDesc_Org) Then
         mLock.UnlockUI
         If MskOrg.Enabled Then MskOrg.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

Validate_OrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Org_Address")
   err.Raise gErrhandler.LastErrNo, "Validate_Org_Address", gErrhandler.LastErrMsg
End Function

Private Function Validate_EQ_Typecode(txtEQ_TypeCode As SmartTextBox, txtDesc_EQ_TypeCode As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

Validate_EQ_Typecode = False

If Not isRequire Then
   If Trim$(txtEQ_TypeCode.Text) = "" Then
      Validate_EQ_Typecode = True
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtEQ_TypeCode.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtEQ_TypeCode.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
   End If
End If

If Not Check_Type_machine(txtEQ_TypeCode, pCation) Then
   GoTo BEFORE_EXIT
Else
   If Not GetEQ_Type_Code(txtEQ_TypeCode, txtDesc_EQ_TypeCode, pCation) Then
      GoTo BEFORE_EXIT
   End If
End If

Validate_EQ_Typecode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EQ_TypeCode")
   err.Raise gErrhandler.LastErrNo, "Validate_EQ_TypeCode", gErrhandler.LastErrMsg
End Function

Private Function Check_Type_machine(txtEqType As SmartTextBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Check_Type_machine = False
If Len(txtEqType.Text) <> 2 Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Check_Type_machine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Type_machine")
   err.Raise gErrhandler.LastErrNo, "Check_Type_machine", gErrhandler.LastErrMsg
End Function

Private Function GetEQ_Type_Code(txtEqType As SmartTextBox, txtDescEqType As SmartTextBox, ByVal pCation As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sEQ_Type As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Type_Code = False

sEQ_Type = Trim$(txtEqType.Text)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT

mServiceName = "E1_GetEquipType"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDescEqType.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
pData(1) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME_EN")
txtDescEqType.Text = pData(0)

GetEQ_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Type_Code")
   err.Raise gErrhandler.LastErrNo, "GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call SelectFile

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   txtToFile.Text = cmdDialog.FileName

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = SCREENNO(MODULE_NAME)
   frmMain.lblScreenName.Caption = TITLE_NAME

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SETUI()
On Error GoTo ErrHandle
Dim i As Long

 COUNT_REP = fraReport.count

 fraMain.Top = CONST_FRA_MAIN_TOP
 fraMain.Left = CONST_FRA_MAIN_LEFT
 fraMain.Width = CONST_FRA_MAIN_WIDTH
 fraMain.Height = CONST_FRA_MAIN_HEIGHT
 
 fraFile.Top = CONST_FRA_FILE_TOP
 fraFile.Left = CONST_FRA_FILE_LEFT
 fraFile.Width = CONST_FRA_FILE_WIDTH
 fraFile.Height = CONST_FRA_FILE_HEIGHT
 
 fraPrint.Top = CONST_FRA_PRINT_TOP
 fraPrint.Left = CONST_FRA_PRINT_LEFT
 fraPrint.Width = CONST_FRA_PRINT_WIDTH
 fraPrint.Height = CONST_FRA_PRINT_HEIGHT
 fraPrint.BorderStyle = 0
 
 TreeReport.Top = CONST_TREE_TOP
 TreeReport.Left = CONST_TREE_LEFT
 TreeReport.Width = CONST_TREE_WIDTH
 TreeReport.Height = CONST_TREE_HEIGHT

 For i = 0 To COUNT_REP - 1
   fraReport(i).Top = CONST_FRA_CONDITION_TOP
   fraReport(i).Left = CONST_FRA_CONDITION_LEFT
   fraReport(i).Width = CONST_FRA_CONDITION_WIDTH
   fraReport(i).Height = CONST_FRA_CONDITION_HEIGHT
   fraReport(i).Visible = False
 Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True)
   Call SETUI
   Call LoadReport
   chkToFile.Enabled = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LoadReport()
On Error GoTo ErrHandle

   Dim i As Long
   
   For i = 0 To COUNT_REP - 1
      fraReport(i).Visible = False
   Next
   
   With TreeReport
      .Nodes.Clear
      .Nodes.Add , tvwFirst, "EMSF4_0", "เอกสาร"
      i = 1
      .Nodes.Add "EMSF4_0", tvwChild, "EMSF301", i & ". S-2 แผนงานและผลการบริหารหล่อลื่นและการตรวจซ่อมเครื่องจักรกล"
      i = i + 1
      .Nodes.Add "EMSF4_0", tvwChild, "EMSF302", i & ". พ.1-04 ใบเบิก-จ่ายอะไหล่"
      i = i + 1
      .Nodes.Add "EMSF4_0", tvwChild, "EMSF303", i & ". พ.6-08 ใบสั่งการบริการหล่อลื่น"
      i = i + 1
      .Nodes.Add "EMSF4_0", tvwChild, "EMSF304", i & ". พ.6-07 รายงานการรับ-จ่ายน้ำมันหล่อลื่น"
      i = i + 1
      .Nodes.Add "EMSF4_0", tvwChild, "EMSF305", i & ". พ.1-03 ใบสั่งจ่ายน้ำมัน"
      i = i + 1
      .Nodes.Add "EMSF4_0", tvwChild, "EMSF306", i & ". พ.6-09 บัตรบริการเปลี่ยนถ่ายน้ำมัน"
      i = i + 1
      .Nodes.Add "EMSF4_0", tvwChild, "EMSF307", i & ". SD-1,2,3 ตารางการบำรุงรักษาและบริการหล่อลื่น"
      i = 1
      .Nodes.Add , tvwFirst, "EMSR4_0", "รายงาน"
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR302", i & ". รายงานสรุปใบเบิก-จ่ายอะไหล่"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR303", i & ". รายงานสรุปใบสั่งการบริการหล่อลื่น"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR304", i & ". รายงานสรุปการรับ-จ่ายน้ำมัน"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR305", i & ". รายงานสรุปใบสั่งจ่ายน้ำมัน"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR306", i & ". รายงานสรุปบัตรบริการเปลี่ยนถ่ายน้ำมัน"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR307", i & ". รายงานเครื่องจักรกลที่ครบกำหนดบำรุงรักษาและบริการหล่อลื่น"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR308", i & ". รายงานประวัติการบริการหล่อลื่น/ซ่อมบำรุง/ซ่อมปรับปรุงสภาพรายเครื่องจักร"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR309", i & ". รายงานแสดงเครื่องจักรกล/ยานพาหนะที่เข้ารับบริการ"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR310", i & ". รายงานแสดงจำนวนเครื่องจักรกล/ยานพาหนะที่เข้ารับบริการ"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR311", i & ". รายงานแสดงจำนวนครั้งที่รับบริการหล่อลื่นของเครื่องจักรกล"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR312", i & ". รายงานเครื่องจักรกลที่ไม่ได้เข้ารับบริการ"
      .Nodes("EMSF4_0").Expanded = True
      .Nodes("EMSR4_0").Expanded = True
      
      'แบบฟอร์ม และ รายงาน ของ E5 ระบบ ซ่อมใหญ่
      .Nodes.Add , tvwFirst, "EMSF5_0", "เอกสาร ระบบซ่อมใหญ่"
      i = 1
      .Nodes.Add "EMSF5_0", tvwChild, "EMSF501", i & ". แผนขอซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ S-4(แผน)"
      i = i + 1
      .Nodes.Add "EMSF5_0", tvwChild, "EMSF502", i & ". รายละเอียดประกอบแผนซ่อมปรับปรุงสภาพเครื่องจักรกล/ยานพาหนะ"
      i = i + 1
      .Nodes.Add "EMSF5_0", tvwChild, "EMSF503", i & ". แผนซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ ที่ได้รับการอนุมัติ"
      i = i + 1
      .Nodes.Add "EMSF5_0", tvwChild, "EMSF504", i & ". ผลซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ S-4(ผล)"
      i = 1
      .Nodes.Add , tvwFirst, "EMSR5_0", "รายงาน ระบบซ่อมใหญ่"
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR501", i & ". รายงานสรุปแผนขอซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ แยกตามรหัสประเภทเครื่องจักรกล"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR502", i & ". รายงานสรุปแผนขอซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ แยกตามศูนย์เครื่องจักรกลต้นสังกัด"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR503", i & ".  รายงานสรุปแผนการซ่อมปรับปรุงสภาพที่ได้รับการอนุมัติ แยกตามศูนย์เครื่องจักรกลผู้ทำแผน"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR504", i & ".  รายงานสรุปแผนการซ่อมปรับปรุงสภาพที่ได้รับการอนุมัติ แยกตามศูนย์เครื่องจักรกลที่ซ่อม"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR505", i & ".  รายงานสรุปความคืบหน้าการซ่อมปรับปรุงสภาพ แยกตามศูนย์เครื่องจักรกลผู้ทำแผน"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR506", i & ".  รายงานสรุปความคืบหน้าการซ่อมปรับปรุงสภาพ แยกตามศูนย์เครื่องจักรกลที่ซ่อม"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR507", i & ".  รายงานสรุปจำนวนความคืบหน้าการซ่อมปรับปรุงสภาพ แยกตามศูนย์เครื่องจักรกลผู้ทำแผน"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR508", i & ". รายงานสรุปจำนวนความคืบหน้าการซ่อมปรับปรุงสภาพ แยกตามศูนย์เครื่องจักรกลที่ซ่อม"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR509", i & ". รายงานสรุปจำนวนนเงินตามแผนซ่อมปรับปรุงสภาพเครื่องจักรและยานพาหนะ แยกตามรหัสเครื่องจักร"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR510", i & ". รายงานสรุปจำนวนนเงินตามแผนซ่อมปรับปรุงสภาพเครื่องจักรและยานพาหนะ แยกตามศูนย์เครื่องจักรกลต้นสังกัด"
      .Nodes("EMSF5_0").Expanded = True
      .Nodes("EMSR5_0").Expanded = True
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReport")
   err.Raise gErrhandler.LastErrNo, "LoadReport", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = mID$(pData, 1, 3)
sOrgSubCode = mID$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDesc As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
pData(6) = SASDGetValue(gSASc, rcode, "ADDR1")
pData(7) = SASDGetValue(gSASc, rcode, "ADDR2")
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.Tag = Trim$(pData(0))
txtDesc.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Sub treeReport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

       Call TreeReportClick
       
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "treeReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub TreeReportClick()
On Error GoTo ErrHandle
Dim i As Integer
     
   'ซ่อน
   fraCondition.Visible = False
   For i = 0 To COUNT_REP - 1
      fraReport(i).Top = CONST_FRA_CONDITION_TOP
      fraReport(i).Visible = False
   Next
  
   chkToFile.Enabled = True
   chkToFile.Value = CHK_FALSE
   txtToFile.Text = ""
   
   'Set Screen Report
   Select Case TreeReport.SelectedItem.Key
      Case "EMSR301"
         
      Case "EMSR302"
         
      Case "EMSR501"
         fraReport(0).Visible = True
      Case Else
         chkToFile.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TreeReportClick")
   err.Raise gErrhandler.LastErrNo, "TreeReportClick", gErrhandler.LastErrMsg
End Sub

Private Sub txtEq_Type_501_Change(Index As Integer)
On Error GoTo ErrHandle

txtDescEq_Type_501(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_501_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type_501_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEq_Type_501(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_501_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_501_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_501)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_501_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
