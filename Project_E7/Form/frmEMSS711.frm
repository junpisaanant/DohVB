VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmEMSS711 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7485
   ClientLeft      =   -330
   ClientTop       =   345
   ClientWidth     =   11865
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7485
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1620
      TabIndex        =   16
      Top             =   6480
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5520
         TabIndex        =   19
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   17
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   18
         Top             =   180
         Width           =   4125
         _ExtentX        =   7276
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
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   435
      Left            =   180
      TabIndex        =   15
      Top             =   6570
      Width           =   1395
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   435
      Left            =   10095
      TabIndex        =   20
      Top             =   6570
      Width           =   1395
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6480
      Left            =   75
      TabIndex        =   21
      Top             =   -15
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1485
         Left            =   90
         TabIndex        =   22
         Top             =   225
         Width           =   11445
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   6120
            Style           =   2  'Dropdown List
            TabIndex        =   32
            Top             =   1080
            Width           =   1755
         End
         Begin VB.ComboBox cboReturnType 
            Height          =   315
            Left            =   1710
            Style           =   2  'Dropdown List
            TabIndex        =   30
            Top             =   1080
            Width           =   2625
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2415
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   300
            Width           =   315
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   3
            Left            =   6840
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   300
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   9075
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   690
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   7170
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   690
            Width           =   375
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   4695
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   690
            Width           =   315
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   24
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   23
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   390
            Left            =   9810
            TabIndex        =   13
            Top             =   615
            Width           =   1395
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   390
            Left            =   9810
            TabIndex        =   12
            Top             =   165
            Width           =   1395
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1710
            TabIndex        =   6
            Top             =   690
            Width           =   2940
            _ExtentX        =   5186
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   20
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   6120
            TabIndex        =   8
            Top             =   690
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   8010
            TabIndex        =   10
            Top             =   690
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2775
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   300
            Width           =   2250
            _ExtentX        =   3969
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Left            =   1710
            TabIndex        =   0
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgNameTo 
            Height          =   315
            Left            =   7200
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   300
            Width           =   2430
            _ExtentX        =   4286
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin MSMask.MaskEdBox mskOrgCodeTo 
            Height          =   300
            Left            =   6135
            TabIndex        =   3
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5595
            TabIndex        =   33
            Top             =   1110
            Width           =   465
         End
         Begin VB.Label lblReturnType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทการคืน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   600
            TabIndex        =   31
            Top             =   1110
            Width           =   1050
         End
         Begin VB.Label lblOrgCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   90
            TabIndex        =   29
            Top             =   315
            Width           =   1545
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5850
            TabIndex        =   28
            Top             =   345
            Width           =   180
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7740
            TabIndex        =   27
            Top             =   735
            Width           =   180
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตั้งแต่วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5040
            TabIndex        =   26
            Top             =   735
            Width           =   1020
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "เอกสารรับคืนเลขที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   375
            TabIndex        =   25
            Top             =   735
            Width           =   1290
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4665
         Left            =   90
         TabIndex        =   14
         Top             =   1755
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   8229
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   5
         Column(1)       =   "frmEMSS711.frx":0000
         Column(2)       =   "frmEMSS711.frx":0168
         Column(3)       =   "frmEMSS711.frx":0290
         Column(4)       =   "frmEMSS711.frx":03E8
         Column(5)       =   "frmEMSS711.frx":0510
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS711.frx":0634
         FormatStyle(2)  =   "frmEMSS711.frx":0790
         FormatStyle(3)  =   "frmEMSS711.frx":0840
         FormatStyle(4)  =   "frmEMSS711.frx":08F4
         FormatStyle(5)  =   "frmEMSS711.frx":09CC
         FormatStyle(6)  =   "frmEMSS711.frx":0A84
         ImageCount      =   0
         PrinterProperties=   "frmEMSS711.frx":0B64
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7740
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS711"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mGridEX As CGridEX
Private mArray As CGrdArray
Private mClsReport As clsReport
Private mLock As clsLockUI

Private Const MODULE_NAME = "frmEMSS711"
Private Const TITLE_NAME = "สืบค้นการรับคืน"
Private Const SCREEN_ID = "EMSS711"
Private Const FilterPic = "Text (*.txt)|*.txt"

'GRID DATA
Private Const CONST_COL_COUNT = 16
Private Const CONST_COUNT = 0
Private Const CONST_DOC_DATE = 1
Private Const CONST_ORG_ID = 2
Private Const CONST_ORG_CODE = 3
Private Const CONST_ORG_NAME = 4
Private Const CONST_DOC_NO = 5
Private Const CONST_RETURN_PART_TYPE_NAME = 6
Private Const CONST_RETURN_MAKE_NAME = 7
Private Const CONST_RETURN_PART_NAME = 8
Private Const CONST_RETURN_QUANTITY = 9
Private Const CONST_RETURN_UNIT_NAME = 10
Private Const CONST_RETURN_NAME = 11
Private Const CONST_RETURN_TYPE = 12
Private Const CONST_REMARK = 13
Private Const CONST_REC_DATE = 14
Private Const CONST_STATUS = 15

Private mOrgID As String
Private mErrCode As Long

Private Sub cboReturnType_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReturnType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = CHECKED Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".txt"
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

Private Sub cmdClear_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClickCalendar(mskDate(index))
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS711 = Nothing

   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS711

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hWnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   Exit Sub
ErrHandle:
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

   If Not ValidateData Then
      mArray.Clear
      mGridEX.Rebind
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      mArray.Clear
      mGridEX.Rebind
      cmdPrint.Enabled = False
      chkToFile.value = False
      Frame3.Enabled = False
   Else
      cmdPrint.Enabled = True
      Frame3.Enabled = True
      mLock.UnlockUI
      grdData.SetFocus
   End If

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

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

  If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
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

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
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

Private Sub cmdView_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sData As String
   Dim Frm As Form
   
   Screen.MousePointer = vbHourglass
   Select Case index
      Case 0
         Set Frm = New frmEMSS728
         Frm.gService_Name = "สำนักและหน่วยงาน ภายในกรมทางหลวงทั้งหมด"
         'Frm.gAmphur_Level = "N"
         Load Frm
         Frm.show vbModal
      
         If Not Frm.SelectCancel Then
            mOrgID = CLng(Frm.gORG_ID)
            mskOrgCode.Text = Frm.gORG_CODE + "-" + Frm.gORG_SUBCODE
            txtOrgName.Text = Frm.gOrg_Name
         End If
         mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus
         Unload Frm
      Case 1
         Set Frm = New frmEMSS724
         Load Frm
         Frm.FromSearch = True
         Frm.show vbModal
         sData = Frm.gDOC_NO
         If Len(sData) > 0 Then txtDocNo.Text = sData
         mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
         Unload Frm
   End Select

   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With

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
   

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is OptionButton Then
         obj.value = False
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = 0
      End If
   Next

   mskOrgCode.Text = gConstOrgFormat
   mskOrgCodeTo.Text = gConstOrgFormat
   mskDate(0) = gConstMskDate
   mskDate(1) = gConstMskDate
   mOrgID = ""
   Call ClearGrid
   mLock.UnlockUI
   mskOrgCode.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
      cmdPrint.Enabled = False
      chkToFile.value = False
      Frame3.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mGridEX = New CGridEX
   Set mArray = New CGrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ทำเอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงหน่วยงาน", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบรับคืน", 4, jgexAlignLeft)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้คืน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการคืน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REC_DATE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
   
   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mArray.Init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , False)

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.Init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   Call InitGrid
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   cboReturnType.Clear
   cboReturnType.AddItem "ทั้งหมด"
   cboReturnType.AddItem RETURN_TYPE_DESC_P
   cboReturnType.AddItem RETURN_TYPE_DESC_D
   cboReturnType.AddItem RETURN_TYPE_DESC_O
   cboReturnType.AddItem RETURN_TYPE_DESC_C
   cboReturnType.listindex = 0
   
   cboStatus.Clear
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem RETURN_STATUS_O_DESC
   cboStatus.AddItem RETURN_STATUS_S_DESC
   cboStatus.AddItem RETURN_STATUS_C_DESC
   cboStatus.listindex = 0
   
   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.Org_Name
   mOrgID = gUser.Org_ID
   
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim sCompare As Long

   ValidateData = False
   
   If (Trim$(mskOrgCode.Text) = gConstOrgFormat And Trim$(mskOrgCodeTo.Text) = gConstOrgFormat And Trim$(txtDocNo.Text) = "" And _
       Trim$(mskDate(0).Text) = gConstMskDate And Trim$(mskDate(1).Text) = gConstMskDate) Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_OrgCode_FromTo(mskOrgCode, mskOrgCodeTo, txtOrgName, txtOrgNameTo, False, True, "ศูนย์เครื่องจักรกล จาก", "ศูนย์เครื่องจักรกล ถึง") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , "ตั้งแต่วันที่", , False) Then
      mLock.UnlockUI
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , "ถึงวันที่", , False) Then
      mLock.UnlockUI
      If mskDate(1).Enabled Then
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "ตั้งแต่วันที่", "ถึงวันที่") Then
      mLock.UnlockUI
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim pRef As Long
   Dim nRows As Long
   Dim nCols As Long
   Dim lRows As Long
   Dim lcols As Long
   Dim sData As String
   Dim pData() As String
   Dim blnFlagOverLimitRows As Boolean
   Dim bEOF As Boolean

   LoadData = False
   mArray.Clear
   mGridEX.Rebind

   pSASD = gSASc.SASDAlloc
   If Not AddVariable(pSASD) Then
      GoTo BEFORE_EXIT
   End If

'   pRef = gSASc.CallService("E7_SrhReturn", pSASD, CALL_SERVICE_TIMEOUT)
'   If pRef <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E7_SrhReturn" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E7_SrhReturn", pSASD, pRef, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pRef, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
      blnFlagOverLimitRows = True
   ElseIf Not SASDShow_Return_Get(gSASc, pRef) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   nRows = CLng(SASDGetValue(gSASc, pRef, "ROW_COUNT"))
   nCols = CLng(SASDGetValue(gSASc, pRef, "COL_COUNT"))

   ReDim pData(0 To CONST_COL_COUNT) As String

   For lRows = 0 To nRows - 1
      lcols = 1
      sData = SASDGetValue_Array(gSASc, pRef, "RECORD", lRows)

      pData(CONST_COUNT) = lRows + 1
      pData(CONST_DOC_DATE) = ThaiDate(GetParam(sData, lcols, bEOF), True)
      pData(CONST_ORG_ID) = GetParam(sData, lcols, bEOF)
      pData(CONST_ORG_CODE) = GetParam(sData, lcols, bEOF)
      pData(CONST_ORG_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_DOC_NO) = GetParam(sData, lcols, bEOF)
      pData(CONST_RETURN_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_REMARK) = GetParam(sData, lcols, bEOF)

      pData(CONST_RETURN_PART_TYPE_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_RETURN_MAKE_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_RETURN_PART_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_RETURN_QUANTITY) = Format_Number(GetParam(sData, lcols, bEOF), 0)
      pData(CONST_RETURN_UNIT_NAME) = GetParam(sData, lcols, bEOF)

      pData(CONST_REC_DATE) = ThaiDate(GetParam(sData, lcols, bEOF))
      pData(CONST_RETURN_TYPE) = DecodeReturnType(GetParam(sData, lcols, bEOF))
      pData(CONST_STATUS) = DecodeStatus(GetParam(sData, lcols, bEOF))

      mArray.Add pData
   Next lRows

   mGridEX.Rebind

   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & nRows & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   End If

   LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function AddVariable(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle

   Dim sDocNo As String
   Dim sDocNoLike As String

   AddVariable = False
   
   sDocNo = ReplaceStarWithPercent(Trim$(txtDocNo.Text), sDocNoLike)
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Trim$(mskOrgCode.Text) <> gConstOrgFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID_SRH", mOrgID) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtDocNo.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   End If
   
   If (Trim$(mskDate(0).Text) <> gConstMskDate) And (Trim$(mskDate(1).Text) = gConstMskDate) Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
   End If
   
   If (Trim$(mskDate(0).Text) <> gConstMskDate) And (Trim$(mskDate(1).Text) <> gConstMskDate) Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TO_DATE", DateDMY2YMD(Trim$(mskDate(1).Text))) Then GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO_LIKE", sDocNoLike) Then GoTo BEFORE_EXIT
   
   If Trim$(mskOrgCode.Text) <> gConstOrgFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FROM", Replace(Trim(mskOrgCode.Text), "-", "")) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCodeTo.Text) <> gConstOrgFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", Replace(Trim(mskOrgCodeTo.Text), "-", "")) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RETURN_TYPE", EncodeReturnType(cboReturnType.listindex)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", EncodeStatus(cboStatus.listindex)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   AddVariable = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVariable")
   Err.Raise gErrhandler.LastErrNo, "AddVariable", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   txtOrgName.Text = ""
   mOrgID = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrgCodeTo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCodeTo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrgCodeTo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sOrgID As String
   Dim sOrgName As String

   If txtOrgNameTo.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      mLock.UnlockUI
      If Not Validate_Org(mskOrgCodeTo, , Label6.Caption) Then mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCodeTo, Label6.Caption, sOrgName, sOrgID) Then mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      txtOrgNameTo.Text = sOrgName
      mOrgID = sOrgID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sOrgID As String
   Dim sOrgName As String

   If mskOrgCode.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      mLock.UnlockUI
      If Not Validate_Org(mskOrgCode, , lblOrgCode.Caption) Then mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCode, lblOrgCode.Caption, sOrgName, sOrgID) Then mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      txtOrgName.Text = sOrgName
      mOrgID = sOrgID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_Change()
On Error GoTo ErrHandle

   txtOrgNameTo.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function EncodeReturnType(index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case index
      Case 0
         EncodeReturnType = "A"
      Case 1
         EncodeReturnType = "P"
      Case 2
         EncodeReturnType = "D"
      Case 3
         EncodeReturnType = "O"
      Case 4
         EncodeReturnType = "C"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeReturnType")
   Err.Raise gErrhandler.LastErrNo, "EncodeReturnType", gErrhandler.LastErrMsg
End Function

Private Function EncodeStatus(index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case index
      Case 0
         EncodeStatus = "A"
      Case 1
         EncodeStatus = RETURN_STATUS_O
      Case 2
         EncodeStatus = RETURN_STATUS_S
      Case 3
         EncodeStatus = RETURN_STATUS_C
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeStatus")
   Err.Raise gErrhandler.LastErrNo, "EncodeStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeReturnType(code As String) As String
On Error GoTo ErrHandle
   
   Select Case code
      Case RETURN_TYPE_P
         DecodeReturnType = RETURN_TYPE_DESC_P
      Case RETURN_TYPE_D
         DecodeReturnType = RETURN_TYPE_DESC_D
      Case RETURN_TYPE_O
         DecodeReturnType = RETURN_TYPE_DESC_O
      Case RETURN_TYPE_C
         DecodeReturnType = RETURN_TYPE_DESC_C
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeReturnType")
   Err.Raise gErrhandler.LastErrNo, "DecodeReturnType", gErrhandler.LastErrMsg
End Function

Private Function DecodeStatus(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case RETURN_STATUS_O
         DecodeStatus = RETURN_STATUS_O_DESC
      Case RETURN_STATUS_S
         DecodeStatus = RETURN_STATUS_S_DESC
      Case RETURN_STATUS_C
         DecodeStatus = RETURN_STATUS_C_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeStatus", gErrhandler.LastErrMsg
End Function

