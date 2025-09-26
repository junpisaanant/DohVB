VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS226 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7170
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   11760
   LinkTopic       =   "Form1"
   ScaleHeight     =   7170
   ScaleWidth      =   11760
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   1155
      Left            =   90
      TabIndex        =   13
      Top             =   5370
      Width           =   11535
      Begin EMS.SmartTextBox txtNET_RENT_AMT 
         Height          =   315
         Left            =   8100
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   660
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtINV_AMT 
         Height          =   315
         Left            =   2760
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   270
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtNOT_AMT 
         Height          =   315
         Left            =   8100
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   270
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมค่าเช่าที่ยังไม่เก็บ (บาท)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5820
         TabIndex        =   16
         Top             =   270
         Width           =   2070
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมค่าเช่าที่เก็บแล้ว (บาท)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   570
         TabIndex        =   15
         Top             =   270
         Width           =   1980
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมค่าเช่าทั้งหมด (บาท)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6045
         TabIndex        =   14
         Top             =   720
         Width           =   1845
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1500
      TabIndex        =   12
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   6
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5430
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   7
         Top             =   180
         Width           =   4155
         _ExtentX        =   7329
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10245
      TabIndex        =   9
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1215
      Left            =   90
      TabIndex        =   2
      Top             =   0
      Width           =   11505
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   6575
         Style           =   1  'Graphical
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   750
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2105
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   750
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10080
         TabIndex        =   1
         Top             =   200
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10080
         TabIndex        =   3
         Top             =   560
         Width           =   1335
      End
      Begin MSMask.MaskEdBox mskOrg_code 
         Height          =   300
         Index           =   0
         Left            =   1385
         TabIndex        =   0
         Top             =   750
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1380
         TabIndex        =   20
         Top             =   360
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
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
      Begin EMS.SmartTextBox txtOrg_name 
         Height          =   315
         Index           =   1
         Left            =   6930
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   750
         Width           =   3090
         _ExtentX        =   5450
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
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
      Begin EMS.SmartTextBox txtOrg_name 
         Height          =   315
         Index           =   0
         Left            =   2460
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   750
         Width           =   3090
         _ExtentX        =   5450
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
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
      Begin MSMask.MaskEdBox mskOrg_code 
         Height          =   300
         Index           =   1
         Left            =   5855
         TabIndex        =   25
         Top             =   750
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   5600
         TabIndex        =   26
         Top             =   795
         Width           =   180
      End
      Begin VB.Label lblBudgetYear 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   440
         TabIndex        =   21
         Top             =   360
         Width           =   915
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   0
         Left            =   50
         TabIndex        =   11
         Top             =   795
         Width           =   1260
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   6600
      Width           =   1335
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   4080
      Left            =   90
      TabIndex        =   4
      Top             =   1260
      Width           =   11550
      _ExtentX        =   20373
      _ExtentY        =   7197
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS226.frx":0000
      FormatStyle(2)  =   "frmEMSS226.frx":00E0
      FormatStyle(3)  =   "frmEMSS226.frx":023C
      FormatStyle(4)  =   "frmEMSS226.frx":02EC
      FormatStyle(5)  =   "frmEMSS226.frx":03A0
      FormatStyle(6)  =   "frmEMSS226.frx":0478
      FormatStyle(7)  =   "frmEMSS226.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS226.frx":0550
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7620
      Top             =   6630
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS226"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS226"
Private Const SCREEN_ID = "EMSS226"
Private Const TITLE_NAME = "สืบค้นสัญญาเช่าที่อยู่ระหว่างผูกพันสัญญา"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String

Private Const CONST_FR = 0
Private Const CONST_TO = 1

Private mClsReport As clsReport
Private Const FilterPic = "CSV(*.csv)|*.csv |Text (*.txt)|*.txt"
Private mErrCode As Long
Private Enum COL
   SEQ
   DOC_NO
   CON_EFF_DATE
   CON_END_DATE
   ALL_CNT
   NET_RENT_AMT
   INV_CNT
   INV_AMT
   NOT_CNT
   NOT_AMT
   
   DOC_DATE
   RENT_ID
   count
End Enum


Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI: If mskOrg_code(CONST_FR).Enabled Then mskOrg_code(CONST_FR).SetFocus

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub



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




Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS229
   Set frm = New frmEMSS229
   Dim sData As String
   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"
   
   Load frm
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrg_code(Index).Text = Format_Org(sData)
      txtOrg_name(Index).Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   If mskOrg_code(Index).Enabled Then mskOrg_code(Index).SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errCode As Long
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   Load frmPreview
   Call CloneCGridArray(mArray, tmpArray)
   Set mClsReport = New clsRptEMSS226

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = tmpArray
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
BEFORE_EXIT:
   Set tmpArray = Nothing
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set tmpArray = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdSearch_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub MycmdSearch_Click()
On Error GoTo ErrHandle

   If mskOrg_code(CONST_FR).Text = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg(CONST_FR).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskOrg_code(CONST_FR).Enabled Then mskOrg_code(CONST_FR).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(mskOrg_code(CONST_TO).Text) = gConstOrgFormat Then
      mskOrg_code(CONST_TO).Text = Trim$(mskOrg_code(CONST_FR).Text)
   End If
   
   If mskOrg_code(CONST_FR).Text <> gConstOrgFormat Then
      If Len(txtOrg_name(CONST_FR).Text) = 0 Then
         Call GetDataOrg(CONST_FR)
      End If
   End If
   If mskOrg_code(CONST_TO).Text <> gConstOrgFormat Then
      If Len(txtOrg_name(CONST_TO).Text) = 0 Then
         Call GetDataOrg(CONST_TO)
      End If
   End If
   
   If mskOrg_code(CONST_TO).Text <> gConstOrgFormat Then
      If mskOrg_code(CONST_FR).Text = gConstOrgFormat Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblOrg(CONST_FR).Caption, vbNewLine & "กรุณาใส่ศูนย์เครื่องจักรกลเริ่มต้นก่อนศูนย์เครื่องจักรกลสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskOrg_code(CONST_FR).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If mskOrg_code(CONST_FR).Text <> gConstOrgFormat Then
      If Not Validate_MskOrgAddress(mskOrg_code(CONST_TO), False, lblOrg(CONST_FR).Caption) Then
         mLock.UnlockUI
         mskOrg_code(CONST_TO).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtBudgetYear.Text) <> "" Then
      If Len(txtBudgetYear.Text) < 4 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, lblBudgetYear.Caption, "จำนวนปีงบประมาณต้องมี 4 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtBudgetYear.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   Call LoadData
   cmdPrint.Enabled = True
   Frame3.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSearch_Click", gErrhandler.LastErrMsg
End Sub

Private Function GetDataOrg(Index As Long) As Boolean
On Error GoTo ErrHandle
   Dim sOrg_name As String
   Dim sORG_ID As String
   Dim sSERVICE_OPTION As String
      GetDataOrg = False
      
      If Not Validate_Org(mskOrg_code(Index), , lblOrg(Index).Caption) Then mLock.UnlockUI: If mskOrg_code(Index).Enabled Then mskOrg_code(Index).SetFocus: GoTo BEFORE_EXIT
      sSERVICE_OPTION = "I"
      If Not LoadDataOrg(mskOrg_code(Index), lblOrg(Index).Caption, sOrg_name, sORG_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrg_code(Index).Enabled Then mskOrg_code(Index).SetFocus: GoTo BEFORE_EXIT
      txtOrg_name(Index).Text = sOrg_name
      mskOrg_code(Index).tag = sORG_ID
      
      GetDataOrg = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataOrg")
   Err.Raise gErrhandler.LastErrNo, "GetDataOrg", gErrhandler.LastErrMsg
End Function

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectFile
   DoEvents
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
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
Dim PathName As String

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.filename
   
   If PathName = "" Then
      txtToFile.Text = ""
      txtToFile.Locked = True
      chkToFile.value = Unchecked
      cmdToFile.Enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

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
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call InitGrid
   mskOrg_code(CONST_FR).Mask = gConstOrg
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   mskOrg_code(CONST_FR).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrg_name(CONST_FR).Text = gUser.ORG_NAME
   mskOrg_code(CONST_FR).tag = gUser.ORG_ID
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
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS226 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridDetail, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาเช่า", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เช่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึงวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนงวดทั้งหมด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนค่าเช่า (บาท)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนงวดที่เรียกเก็บแล้ว", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าที่เรียกเก็บแล้ว(บาท)", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนงวดที่ยังไม่เรียกเก็บ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าที่ยังไม่เรียกเก็บ(บาท)", 2, jgexAlignRight)
   
   m_TotalWidth = 19

   Call CrateGrid(GridDetail, m_GXColumns, m_TotalWidth)

   Call mArray.init(COL.count)

   Call mGridEX.InitObject(GridDetail, mArray, , False)
   
    GridDetail.Columns(1).Width = 615
    GridDetail.Columns(2).Width = 2880
    GridDetail.Columns(3).Width = 1350
    GridDetail.Columns(4).Width = 1290
    GridDetail.Columns(5).Width = 1395
    GridDetail.Columns(6).Width = 1755
    GridDetail.Columns(7).Width = 1960 '1680
    GridDetail.Columns(8).Width = 2010
    GridDetail.Columns(9).Width = 2045
    GridDetail.Columns(10).Width = 2115
   

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData() As String
Dim i As Long, lngRowCount As Long, lngColCount As Long
Dim sumInv As Double
Dim sumNot As Double
Dim sumAll As Double
Dim cls As clsPipeData

   LoadData = False
   mArray.Clear
   mGridEX.Rebind

   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT


   If Not CallService(gSASc, "E2_SrhRentBond", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT


   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   lngRowCount = Val(gSASc.SASDGetValue(rcode, "ROW_COUNT"))
   
   If Not cls.init(gSASc, ColumnPipe, lngRowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.ALL_CNT, "ALL_CNT")
   Call cls.SetValue(COL.CON_EFF_DATE, "CON_EFF_DATE")
   Call cls.SetValue(COL.CON_END_DATE, "CON_END_DATE")
   Call cls.SetValue(COL.DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.INV_AMT, "INV_AMT")
   Call cls.SetValue(COL.INV_CNT, "INV_CNT")
   Call cls.SetValue(COL.NET_RENT_AMT, "NET_RENT_AMT")
   Call cls.SetValue(COL.NOT_AMT, "NOT_AMT")
   Call cls.SetValue(COL.NOT_CNT, "NOT_CNT")
   Call cls.SetValue(COL.RENT_ID, "RENT_ID")
   
   ReDim pData(COL.count) As String
   mArray.Clear
   sumInv = 0
   sumNot = 0
   sumAll = 0
   
   For i = 0 To lngRowCount - 1
      pData(COL.SEQ) = i + 1
      pData(COL.ALL_CNT) = Format_Number(cls.GetValue(COL.ALL_CNT), 0)
      pData(COL.CON_EFF_DATE) = ThaiDate(cls.GetValue(COL.CON_EFF_DATE))
      pData(COL.CON_END_DATE) = ThaiDate(cls.GetValue(COL.CON_END_DATE))
      pData(COL.DOC_DATE) = cls.GetValue(COL.DOC_DATE)
      pData(COL.DOC_NO) = cls.GetValue(COL.DOC_NO)
      pData(COL.INV_AMT) = Format_Number(cls.GetValue(COL.INV_AMT))
      pData(COL.INV_CNT) = Format_Number(cls.GetValue(COL.INV_CNT), 0)
      pData(COL.NET_RENT_AMT) = Format_Number(cls.GetValue(COL.NET_RENT_AMT))
      pData(COL.NOT_AMT) = Format_Number(cls.GetValue(COL.NOT_AMT))
      pData(COL.NOT_CNT) = Format_Number(cls.GetValue(COL.NOT_CNT), 0)
      pData(COL.RENT_ID) = cls.GetValue(COL.RENT_ID)
      
      sumInv = sumInv + CDbl(Format_Number(pData(COL.INV_AMT), , False))
      sumNot = sumNot + CDbl(Format_Number(pData(COL.NOT_AMT), , False))
      sumAll = sumAll + CDbl(Format_Number(pData(COL.NET_RENT_AMT), , False))
      mArray.Add pData
   Next i
   
   txtINV_AMT.Text = Format_Number(sumInv)
   txtNET_RENT_AMT.Text = Format_Number(sumAll)
   txtNOT_AMT.Text = Format_Number(sumNot)
   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function AddVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sDOH_ID As String

' วันที่เริ่มเช่า
'END_DATE วันเช่าหลังสุด

Dim sFormat As String
Dim pBudgetYear As String
Dim pOrgCodeFrom As String
Dim pOrgCodeTo As String
Dim pTmp1 As String
Dim pTmp2 As String

   pBudgetYear = ""
   pOrgCodeFrom = ""
   pOrgCodeTo = ""
   
   If Trim$(txtBudgetYear.Text) <> "" Then
      pBudgetYear = Trim$(txtBudgetYear.Text)
   End If
   
   If Trim$(mskOrg_code(CONST_FR).Text) <> gConstOrgFormat Then
      pTmp1 = ""
      pTmp2 = ""
      pTmp1 = Mid$(Trim$(mskOrg_code(CONST_FR).Text), 1, 3)
      pTmp2 = Mid$(Trim$(mskOrg_code(CONST_FR).Text), 5, 2)
      pOrgCodeFrom = pTmp1 & pTmp2
   End If
   
   If Trim$(mskOrg_code(CONST_TO).Text) <> gConstOrgFormat Then
      pTmp1 = ""
      pTmp2 = ""
      pTmp1 = Mid$(Trim$(mskOrg_code(CONST_TO).Text), 1, 3)
      pTmp2 = Mid$(Trim$(mskOrg_code(CONST_TO).Text), 5, 2)
      pOrgCodeTo = pTmp1 & pTmp2
   End If

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", pBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_FR", pOrgCodeFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_TO", pOrgCodeTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      
   AddVarData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
End Function

Private Sub mskOrg_code_Change(Index As Integer)
On Error GoTo ErrHandle
   txtOrg_name(Index).Text = ""
   
   cmdPrint.Enabled = False: chkToFile.value = False: Frame3.Enabled = False:
   txtINV_AMT.Text = ""
   txtNOT_AMT.Text = ""
   txtNET_RENT_AMT.Text = ""
   
   
   If mArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mArray.Clear
   mGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_code_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim orgCode As String
Dim orgName As String
Dim orgId As String
Dim orgSubCode As String

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg(orgCode, orgSubCode, orgId, orgName, mskOrg_code(Index)) Then GoTo BEFORE_EXIT
   
   mskOrg_code(Index).Text = Format_Org(orgCode & orgSubCode)
   txtOrg_name(Index).Text = orgName
   mskOrg_code(Index).tag = orgId
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_KeyPress")
   Err.Raise gErrhandler.LastErrNo, "mskOrg_code_KeyPress", gErrhandler.LastErrMsg
End Sub
