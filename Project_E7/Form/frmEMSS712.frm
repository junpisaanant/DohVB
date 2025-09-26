VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS712 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7650
   ClientLeft      =   1275
   ClientTop       =   3240
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   ScaleHeight     =   7650
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1620
      TabIndex        =   30
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   15
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5520
         TabIndex        =   17
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   16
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
      Left            =   405
      TabIndex        =   14
      Top             =   6600
      Width           =   1170
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   435
      Left            =   10455
      TabIndex        =   18
      Top             =   6600
      Width           =   1170
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6525
      Left            =   30
      TabIndex        =   19
      Top             =   -30
      Width           =   11700
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1545
         Left            =   90
         TabIndex        =   20
         Top             =   240
         Width           =   11535
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   1590
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   1050
            Width           =   1785
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   7920
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   675
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   9855
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   675
            Width           =   375
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   2
            Left            =   4695
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   660
            Width           =   315
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   7560
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   285
            Width           =   315
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   23
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   22
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   390
            Left            =   10290
            TabIndex        =   12
            Top             =   630
            Width           =   1170
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   390
            Left            =   10290
            TabIndex        =   11
            Top             =   180
            Width           =   1170
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2355
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   270
            Width           =   315
         End
         Begin EMS.SmartTextBox txtOrgNameFrom 
            Height          =   315
            Left            =   2715
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   270
            Width           =   2295
            _ExtentX        =   4048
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1590
            TabIndex        =   4
            Top             =   660
            Width           =   3045
            _ExtentX        =   5371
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
         Begin EMS.SmartTextBox txtOrgNameTo 
            Height          =   315
            Left            =   7920
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   285
            Width           =   2295
            _ExtentX        =   4048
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   6795
            TabIndex        =   6
            Top             =   675
            Width           =   1080
            _ExtentX        =   1905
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
            Left            =   8745
            TabIndex        =   8
            Top             =   675
            Width           =   1080
            _ExtentX        =   1905
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCodeFrom 
            Height          =   300
            Left            =   1590
            TabIndex        =   0
            Top             =   285
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCodeTo 
            Height          =   300
            Left            =   6795
            TabIndex        =   2
            Top             =   285
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ การรับโอน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   31
            Top             =   1110
            Width           =   1260
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตั้งแต่วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5685
            TabIndex        =   29
            Top             =   705
            Width           =   1020
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8445
            TabIndex        =   28
            Top             =   705
            Width           =   180
         End
         Begin VB.Label lblOrgCodeTo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล ผู้รับโอน"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   5085
            TabIndex        =   27
            Top             =   210
            Width           =   1650
         End
         Begin VB.Label lblOrgCodeFrom 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล ผู้โอน"
            ForeColor       =   &H00000000&
            Height          =   435
            Left            =   240
            TabIndex        =   25
            Top             =   240
            Width           =   1260
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ใบโอนย้ายเลขที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   375
            TabIndex        =   24
            Top             =   660
            Width           =   1155
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4575
         Left            =   90
         TabIndex        =   13
         Top             =   1815
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   8070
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
         ColumnsCount    =   8
         Column(1)       =   "frmEMSS712.frx":0000
         Column(2)       =   "frmEMSS712.frx":0168
         Column(3)       =   "frmEMSS712.frx":029C
         Column(4)       =   "frmEMSS712.frx":03CC
         Column(5)       =   "frmEMSS712.frx":04FC
         Column(6)       =   "frmEMSS712.frx":063C
         Column(7)       =   "frmEMSS712.frx":0764
         Column(8)       =   "frmEMSS712.frx":0890
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS712.frx":09B4
         FormatStyle(2)  =   "frmEMSS712.frx":0B10
         FormatStyle(3)  =   "frmEMSS712.frx":0BC0
         FormatStyle(4)  =   "frmEMSS712.frx":0C74
         FormatStyle(5)  =   "frmEMSS712.frx":0D4C
         FormatStyle(6)  =   "frmEMSS712.frx":0E04
         ImageCount      =   0
         PrinterProperties=   "frmEMSS712.frx":0EE4
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7740
      Top             =   6630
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
Attribute VB_Name = "frmEMSS712"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mGridEX As CGridEX
Private mArray As CGrdArray
Private mClsReport As clsReport
Private mLock As clsLockUI

Private Const MODULE_NAME = "frmEMSS712"
Private Const TITLE_NAME = "สืบค้นการโอนย้ายอะไหล่"
Private Const SCREEN_ID = "EMSS712"
Private Const FilterPic = "Text (*.txt)|*.txt"

Private Const CONST_COL_COUNT = 13
Private Const CONST_COUNT = 0
Private Const CONST_DOC_DATE = 1
Private Const CONST_TRANS_DATE = 2
Private Const CONST_REC_DATE = 3
Private Const CONST_FROM_ORG_ID = 4
Private Const CONST_FROM_ORG_CODE = 5
Private Const CONST_FROM_ORG_NAME = 6
Private Const CONST_TO_ORG_ID = 7
Private Const CONST_TO_ORG_CODE = 8
Private Const CONST_TO_ORG_NAME = 9
Private Const CONST_DOC_NO = 10
Private Const CONST_REMARK = 11
Private Const CONST_FLAG_REC = 12

Private Const CONST_ALL = "ทั้งหมด"
Private Const CONST_BUILD_DOC = "จัดทำเอกสาร"
Private Const CONST_TRAN = "รับโอนแล้ว"
Private Const CONST_NON_TRAN = "ยังไม่รับโอน"

Private Const CONST_BUILD_DOC_CODE = "O"
Private Const CONST_TRAN_CODE = "Y"
Private Const CONST_NON_TRAN_CODE = "N"

Private mErrCode As Long



Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = checked Then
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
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
   Set frmEMSS712 = Nothing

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
      
   Set mClsReport = New clsRptEMSS712

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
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
   
   Screen.MousePointer = vbHourglass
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
   Screen.MousePointer = vbDefault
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

Private Sub cmdView_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sData As String
   Dim frm As Form
   
   Screen.MousePointer = vbHourglass
   Select Case Index
      Case 0
         Set frm = New frmEMSS728
         frm.gService_Name = "สำนักและหน่วยงาน ภายในกรมทางหลวงทั้งหมด"
         'Frm.gAmphur_Level = "N"
         Load frm
         frm.show vbModal
      
         If frm.SelectOK Then
            mskOrgCodeFrom.Text = frm.gORG_CODE + "-" + frm.gORG_SUBCODE
            mskOrgCodeFrom.tag = frm.gORG_ID
            txtOrgNameFrom.Text = frm.gOrg_Name
         End If
         mLock.UnlockUI: If mskOrgCodeFrom.Enabled Then mskOrgCodeFrom.SetFocus
         Unload frm
         
         mArray.Clear
         mGridEX.Rebind
         cmdPrint.Enabled = False
         chkToFile.value = False
         Frame3.Enabled = False
         
      Case 1
         Set frm = New frmEMSS728
         frm.gService_Name = "สำนักและหน่วยงาน ภายในกรมทางหลวงทั้งหมด"
         'Frm.gAmphur_Level = "N"
         Load frm
         frm.show vbModal
      
         If frm.SelectOK Then
            mskOrgCodeTo.Text = frm.gORG_CODE + "-" + frm.gORG_SUBCODE
            mskOrgCodeTo.tag = frm.gORG_ID
            txtOrgNameTo.Text = frm.gOrg_Name
         End If
         mLock.UnlockUI: If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus
         Unload frm
         
         mArray.Clear
         mGridEX.Rebind
         cmdPrint.Enabled = False
         chkToFile.value = False
         Frame3.Enabled = False
         
      Case 2
         Set frm = New frmEMSS715
         frm.ServiceOption = "A"
         frm.TranType = "D"
         Load frm
         frm.show vbModal
         sData = frm.TranNo
         If Len(sData) > 0 Then txtDocNo.Text = sData
         mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
         Unload frm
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
      End If
      If TypeOf obj Is OptionButton Then
         obj.value = False
      End If
   Next

   mskOrgCodeFrom.Text = gConstOrgFormat
   mskOrgCodeFrom.tag = ""
   mskOrgCodeTo.Text = gConstOrgFormat
   mskOrgCodeTo.tag = ""
   mskDate(0) = gConstMskDate
   mskDate(1) = gConstMskDate
   cboStatus.listindex = 0
   Call ClearGrid
   mLock.UnlockUI
   mskOrgCodeFrom.SetFocus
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
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ทำเอกสาร พ.1-26", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่โอน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับโอน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงศูนย์เครื่องจักรกลผู้โอน", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกลผู้โอน", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกลผู้โอน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงหน่วยงานผู้รับโอน", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงานผู้รับโอน", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกลผู้รับโอน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารที่ออกคำสั่ง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุการโอนย้าย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะการรับโอน", 3, jgexAlignLeft)
   m_TotalWidth = 19

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mArray.Init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , True)


   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   grdData.AllowEdit = False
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

   Call mLock.Init(Me)
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   Set mGridEX = New CGridEX
   Set mArray = New CGrdArray
   
   Call InitGrid
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   cboStatus.AddItem CONST_ALL
   cboStatus.AddItem CONST_BUILD_DOC
   cboStatus.AddItem CONST_TRAN
   cboStatus.AddItem CONST_NON_TRAN
   cboStatus.listindex = 0
   
   mskOrgCodeFrom.Text = Format_Org(gUser.ORG_FULLCODE)
   mskOrgCodeFrom.tag = gUser.Org_ID
   txtOrgNameFrom.Text = gUser.Org_Name
   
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

Private Sub mskDate_Change(Index As Integer)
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

Private Sub mskOrgCodeFrom_Change()
On Error GoTo ErrHandle
   
   txtOrgNameFrom.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeFrom_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCodeFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeFrom_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sOrgID As String
   Dim sOrgName As String

   If mskOrgCodeFrom.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      mLock.UnlockUI
      If Not Validate_Org(mskOrgCodeFrom, , lblOrgCodeFrom.Caption) Then mLock.UnlockUI: If mskOrgCodeFrom.Enabled Then mskOrgCodeFrom.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCodeFrom, lblOrgCodeFrom.Caption, sOrgName, sOrgID) Then mLock.UnlockUI: If mskOrgCodeFrom.Enabled Then mskOrgCodeFrom.SetFocus: GoTo BEFORE_EXIT
      mskOrgCodeFrom.tag = sOrgID
      txtOrgNameFrom.Text = sOrgName
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeFrom_KeyDown")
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
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_Change")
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
   If Not mLock Is Nothing Then mLock.UnlockUI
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

   'If mskOrgCodeFrom.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      mLock.UnlockUI
      If Not Validate_Org(mskOrgCodeTo, , lblOrgCodeTo.Caption) Then mLock.UnlockUI: If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCodeTo, lblOrgCodeTo.Caption, sOrgName, sOrgID) Then mLock.UnlockUI: If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
      mskOrgCodeTo.tag = sOrgID
      txtOrgNameTo.Text = sOrgName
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim lng_FROM As Long
Dim lng_TO As Long

   Dim sCompare As Long
   
   ValidateData = False
   
   If (Trim$(mskOrgCodeFrom.Text) = gConstOrgFormat) And (Trim$(mskOrgCodeTo.Text) = gConstOrgFormat) And _
       Trim$(txtDocNo.Text) = "" And Trim$(mskDate(0).Text) = gConstMskDate And Trim$(mskDate(1).Text) = gConstMskDate Then
       Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
       mLock.UnlockUI
       mskOrgCodeFrom.SetFocus
       GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_OrgCode(mskOrgCodeFrom, txtOrgNameFrom, "ศูนย์เครื่องจักรกลผู้โอน", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_OrgCode(mskOrgCodeTo, txtOrgNameTo, "ศูนย์เครื่องจักรกลผู้รับโอน", False) Then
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

'   pRef = gSASc.CallService("E7_SrhTransOrg", pSASD, CALL_SERVICE_TIMEOUT)
'   If pRef <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E7_SrhTransOrg" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E7_SrhTransOrg", pSASD, pRef, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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
   
   ReDim pData(CONST_COL_COUNT - 1) As String

   For lRows = 0 To nRows - 1
      lcols = 1
      sData = SASDGetValue_Array(gSASc, pRef, "RECORD", lRows)
      
      pData(CONST_COUNT) = lRows + 1
      pData(CONST_DOC_DATE) = UserDateToThai(GetParam(sData, lcols, bEOF), True)
      pData(CONST_TRANS_DATE) = UserDateToThai(GetParam(sData, lcols, bEOF), True)
      pData(CONST_REC_DATE) = UserDateToThai(GetParam(sData, lcols, bEOF), True)
      pData(CONST_FROM_ORG_ID) = GetParam(sData, lcols, bEOF)
      pData(CONST_FROM_ORG_CODE) = GetParam(sData, lcols, bEOF)
      pData(CONST_FROM_ORG_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_TO_ORG_ID) = GetParam(sData, lcols, bEOF)
      pData(CONST_TO_ORG_CODE) = GetParam(sData, lcols, bEOF)
      pData(CONST_TO_ORG_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_DOC_NO) = GetParam(sData, lcols, bEOF)
      pData(CONST_REMARK) = GetParam(sData, lcols, bEOF)
      pData(CONST_FLAG_REC) = GetParam(sData, lcols, bEOF)

      If pData(CONST_FLAG_REC) = CONST_BUILD_DOC_CODE Then
         pData(CONST_FLAG_REC) = CONST_BUILD_DOC
      End If
      If pData(CONST_FLAG_REC) = CONST_TRAN_CODE Then
         pData(CONST_FLAG_REC) = CONST_TRAN
      End If
      If pData(CONST_FLAG_REC) = CONST_NON_TRAN_CODE Then
         pData(CONST_FLAG_REC) = CONST_NON_TRAN
      End If
      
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
   Dim sTemp As String
   AddVariable = False
   
   sDocNo = ReplaceStarWithPercent(Trim$(txtDocNo.Text), sDocNoLike)
      
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Trim$(mskOrgCodeFrom.Text) <> gConstOrgFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID_FROM", mskOrgCodeFrom.tag) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCodeTo.Text) <> gConstOrgFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID_TO", mskOrgCodeTo.tag) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtDocNo.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   End If
   
   If (Trim$(mskDate(0).Text) <> gConstMskDate) And (Trim$(mskDate(1).Text) = gConstMskDate) Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
      'If Not SASDAddVar(gSASc, pSASD, "TO_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
   End If
   
   If (Trim$(mskDate(0).Text) <> gConstMskDate) And (Trim$(mskDate(1).Text) <> gConstMskDate) Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TO_DATE", DateDMY2YMD(Trim$(mskDate(1).Text))) Then GoTo BEFORE_EXIT
   End If
      
   sTemp = ""
   If cboStatus.Text = CONST_BUILD_DOC Then
      sTemp = "O"
         If Not SASDAddVar(gSASc, pSASD, "FLAG_REC", sTemp) Then GoTo BEFORE_EXIT
   End If
   If cboStatus.Text = CONST_TRAN Then
      sTemp = "Y"
         If Not SASDAddVar(gSASc, pSASD, "FLAG_REC", sTemp) Then GoTo BEFORE_EXIT
   End If
   If cboStatus.Text = CONST_NON_TRAN Then
      sTemp = "N"
         If Not SASDAddVar(gSASc, pSASD, "FLAG_REC", sTemp) Then GoTo BEFORE_EXIT
   End If
   

   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO_LIKE", sDocNoLike) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   AddVariable = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVariable")
   Err.Raise gErrhandler.LastErrNo, "AddVariable", gErrhandler.LastErrMsg
End Function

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

