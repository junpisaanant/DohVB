VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS710 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7305
   ClientLeft      =   240
   ClientTop       =   1275
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7305
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1620
      TabIndex        =   21
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   22
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5520
         TabIndex        =   24
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   23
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
      TabIndex        =   20
      Top             =   6600
      Width           =   1395
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   435
      Left            =   10095
      TabIndex        =   25
      Top             =   6600
      Width           =   1395
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6495
      Left            =   60
      TabIndex        =   26
      Top             =   30
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1875
         Left            =   180
         TabIndex        =   27
         Top             =   195
         Width           =   11265
         Begin VB.CommandButton cmdMachineNo 
            Caption         =   "..."
            Height          =   300
            Left            =   3255
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   1410
            Width           =   315
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   3
            Left            =   6465
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   285
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6690
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   1035
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   8895
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   1035
            Width           =   375
         End
         Begin VB.ComboBox cboProcess 
            Height          =   315
            ItemData        =   "frmEMSS710.frx":0000
            Left            =   1900
            List            =   "frmEMSS710.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   1035
            Width           =   2625
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   2
            Left            =   8940
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   675
            Width           =   315
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   4200
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   675
            Width           =   315
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   29
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   28
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   435
            Left            =   9540
            TabIndex        =   18
            Top             =   750
            Width           =   1395
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   435
            Left            =   9540
            TabIndex        =   17
            Top             =   255
            Width           =   1395
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2610
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   285
            Width           =   315
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2970
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   285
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
         Begin EMS.SmartTextBox txtF104No 
            Height          =   315
            Left            =   1905
            TabIndex        =   6
            Top             =   660
            Width           =   2250
            _ExtentX        =   3969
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
         Begin EMS.SmartTextBox txtF020No 
            Height          =   315
            Left            =   6645
            TabIndex        =   8
            Top             =   675
            Width           =   2250
            _ExtentX        =   3969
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
            Left            =   5610
            TabIndex        =   11
            Top             =   1035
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
            Left            =   7830
            TabIndex        =   13
            Top             =   1035
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Left            =   1905
            TabIndex        =   0
            Top             =   285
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
            Left            =   6825
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   285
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
            Left            =   5760
            TabIndex        =   3
            Top             =   285
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskMachineNo 
            Height          =   300
            Left            =   1905
            TabIndex        =   15
            Top             =   1410
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   270
            TabIndex        =   37
            Top             =   1440
            Width           =   1560
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5475
            TabIndex        =   36
            Top             =   330
            Width           =   180
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตั้งแต่วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4500
            TabIndex        =   35
            Top             =   1065
            Width           =   1020
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7560
            TabIndex        =   34
            Top             =   1065
            Width           =   180
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นตอนดำเนินการ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   135
            TabIndex        =   33
            Top             =   1065
            Width           =   1695
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใบเบิกข้าม ศูนย์เครื่องจักรกลเลขที่"
            ForeColor       =   &H00000000&
            Height          =   435
            Left            =   4830
            TabIndex        =   32
            Top             =   615
            Width           =   1695
         End
         Begin VB.Label lblOrgCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   255
            TabIndex        =   31
            Top             =   300
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใบเบิก - จ่ายอะไหล่เลขที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   135
            TabIndex        =   30
            Top             =   675
            Width           =   1695
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4260
         Left            =   180
         TabIndex        =   19
         Top             =   2160
         Width           =   11235
         _ExtentX        =   19817
         _ExtentY        =   7514
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   7
         Column(1)       =   "frmEMSS710.frx":0004
         Column(2)       =   "frmEMSS710.frx":016C
         Column(3)       =   "frmEMSS710.frx":02A0
         Column(4)       =   "frmEMSS710.frx":03F8
         Column(5)       =   "frmEMSS710.frx":0568
         Column(6)       =   "frmEMSS710.frx":06C0
         Column(7)       =   "frmEMSS710.frx":0818
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS710.frx":0964
         FormatStyle(2)  =   "frmEMSS710.frx":0AC0
         FormatStyle(3)  =   "frmEMSS710.frx":0B70
         FormatStyle(4)  =   "frmEMSS710.frx":0C24
         FormatStyle(5)  =   "frmEMSS710.frx":0CFC
         FormatStyle(6)  =   "frmEMSS710.frx":0DB4
         ImageCount      =   0
         PrinterProperties=   "frmEMSS710.frx":0E94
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
Attribute VB_Name = "frmEMSS710"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mGridEX As CGridEX
Private mArray As CGrdArray
Private mClsReport As clsReport
Private mLock As clsLockUI

Private Const MODULE_NAME = "frmEMSS710"
Private Const SCREEN_ID = "EMSS710"
Private Const TITLE_NAME = "สืบค้นการเบิกอะไหล่"
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mConstMachineFormat As String
'GRID_DATA
Private Const CONST_COL_COUNT = 16
Private Const CONST_COUNT = 0
Private Const CONST_DOC_DATE = 1
Private Const CONST_ORG_ID = 2
Private Const CONST_ORG_CODE = 3
Private Const CONST_ORG_NAME = 4
Private Const CONST_PART_REQ_ID = 5
Private Const CONST_DOC_NO = 6
Private Const CONST_DOH_NO = 7
Private Const CONST_F020_ID = 8
Private Const CONST_F020_NO = 9
Private Const CONST_F101_ID = 10
Private Const CONST_REQ_STATUS = 11
Private Const CONST_DO_DATE = 12
Private Const CONST_F122_ID = 13
Private Const CONST_F128_ID_1 = 14
Private Const CONST_F128_ID_2 = 15

'REQ_STATUS
Private Const REQ_STATUS_O = "รอดำเนินการ"
Private Const REQ_STATUS_V = "ขอเบิกข้ามหน่วยงาน"
Private Const REQ_STATUS_R = "ขออนุมัติวงเงิน"
Private Const REQ_STATUS_Q = "เปรียบเทียบราคา"
Private Const REQ_STATUS_A = "อนุมัติจัดซื้อ/จ้าง"
Private Const REQ_STATUS_C = "ตรวจรับแล้ว"
Private Const REQ_STATUS_X = "ยกเลิก"

Private mOrgID As String
Private mErrCode As Long

Private Sub cboProcess_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboProcess_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboProcess_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboProcess_Click")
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
   Set frmEMSS710 = Nothing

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

Private Sub cmdMachineNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS_301
   Set frm = New frmEMSS_301
   frm.gFromSrh = True
   frm.show vbModal
   
   If frm.gConfirm Then
'      mDohID = Frm.gDOH_ID
      mskMachineNo.Text = frm.gDOH_NO
   End If
   
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineNo_Click")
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
      
   Set mClsReport = New clsRptEMSS710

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
      
         If Not frm.SelectCancel Then
            mOrgID = CLng(frm.gORG_ID)
            mskOrgCode.Text = frm.gORG_CODE + "-" + frm.gORG_SUBCODE
            txtOrgName.Text = frm.gOrg_Name
         End If
         mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus
         Unload frm
      Case 1
         Set frm = New frmEMSS723
         frm.lSERVICE_OPTION = ""
         Load frm
         frm.show vbModal
         sData = frm.gF104_no
         If Len(sData) > 0 Then txtF104No.Text = sData
         mLock.UnlockUI: If txtF104No.Enabled Then txtF104No.SetFocus
         Unload frm
      Case 2
         Set frm = New frmEMSS727
         Load frm
         frm.show vbModal
         sData = frm.gF020_no
         If Len(sData) > 0 Then txtF020No.Text = sData
         mLock.UnlockUI: If txtF020No.Enabled Then txtF020No.SetFocus
         Unload frm
      Case 3
         Set frm = New frmEMSS728
         frm.gService_Name = "สำนักและหน่วยงาน ภายในกรมทางหลวงทั้งหมด"
         'Frm.gAmphur_Level = "N"
         Load frm
         frm.show vbModal
      
         If Not frm.SelectCancel Then
            mOrgID = CLng(frm.gORG_ID)
            mskOrgCodeTo.Text = frm.gORG_CODE + "-" + frm.gORG_SUBCODE
            txtOrgNameTo.Text = frm.gOrg_Name
         End If
         mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call mLock.Init(Me)
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   Set mGridEX = New CGridEX
   Set mArray = New CGrdArray
   
   Call InitGrid
   Call InitCbo
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mConstMachineFormat = gConstMachineFormat9
   Else ' นอกเงินทุน
      mConstMachineFormat = gConstMachineFormat8
   End If
   mskMachineNo.Mask = GetDohMask
   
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

Private Sub InitCbo()
On Error GoTo ErrHandle
   
   With cboProcess
      .AddItem ("")
      .AddItem (REQ_STATUS_O)
      .AddItem (REQ_STATUS_V)
      .AddItem (REQ_STATUS_R)
      .AddItem (REQ_STATUS_Q)
      .AddItem (REQ_STATUS_A)
      .AddItem (REQ_STATUS_C)
      .AddItem (REQ_STATUS_X)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCbo")
   Err.Raise gErrhandler.LastErrNo, "InitCbo", gErrhandler.LastErrMsg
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
   mskMachineNo.Text = mConstMachineFormat
   mskOrgCode.Text = gConstOrgFormat
   mskOrgCodeTo.Text = gConstOrgFormat
   mskDate(0) = gConstMskDate
   mskDate(1) = gConstMskDate
   cboProcess.listindex = -1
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ทำเอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงหน่วยงาน", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเลขที่ใบเบิก", 3, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเลขที่ใบเบิกข้ามหน่วยงาน", 3, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิกข้ามหน่วยงาน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเลขที่ใบขอซื้อขอจ้าง", 3, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำเอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเลขที่ใบเปรียบเทียบราคา", 3, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเลขที่ใบสั่งซื้อขอจ้าง", 3, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเลขที่ใบตรวจรับ", 3, jgexAlignCenter, , , False)
   
   m_TotalWidth = 19

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mArray.Init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , True)


   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Unload Me
   Set mLock = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

Private Sub mskMachineNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNo_Change")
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

Private Sub mskOrgCodeTo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sOrgID As String
   Dim sOrgName As String

   If mskOrgCodeTo.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sCompare As Long

   ValidateData = False
   
   
   If (Trim$(mskOrgCode.Text) = gConstOrgFormat And Trim$(mskOrgCodeTo.Text) = gConstOrgFormat And Trim$(txtF104No.Text) = "" And Trim$(txtF020No.Text) = "" And _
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
   Dim strTEMP As String

   LoadData = False
   mArray.Clear
   mGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc
   If Not AddVariable(pSASD) Then
      GoTo BEFORE_EXIT
   End If

'   pRef = gSASc.CallService("E7_SrhPay", pSASD, CALL_SERVICE_TIMEOUT)
'   If pRef <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E7_SrhPay" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E7_SrhPay", pSASD, pRef, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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
      pData(CONST_ORG_ID) = GetParam(sData, lcols, bEOF)
      pData(CONST_ORG_CODE) = GetParam(sData, lcols, bEOF)
      pData(CONST_ORG_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_PART_REQ_ID) = GetParam(sData, lcols, bEOF)
      pData(CONST_DOC_NO) = GetParam(sData, lcols, bEOF)
      pData(CONST_DOH_NO) = GetParam(sData, lcols, bEOF)
      pData(CONST_F020_ID) = GetParam(sData, lcols, bEOF)
      pData(CONST_F020_NO) = GetParam(sData, lcols, bEOF)
      pData(CONST_F101_ID) = GetParam(sData, lcols, bEOF)
      
      strTEMP = GetParam(sData, lcols, bEOF)
      Select Case strTEMP
         Case "O": pData(CONST_REQ_STATUS) = REQ_STATUS_O
         Case "V": pData(CONST_REQ_STATUS) = REQ_STATUS_V
         Case "R": pData(CONST_REQ_STATUS) = REQ_STATUS_R
         Case "Q": pData(CONST_REQ_STATUS) = REQ_STATUS_Q
         Case "A": pData(CONST_REQ_STATUS) = REQ_STATUS_A
         Case "C": pData(CONST_REQ_STATUS) = REQ_STATUS_C
         Case "X": pData(CONST_REQ_STATUS) = REQ_STATUS_X
         Case Else: pData(CONST_REQ_STATUS) = ""
      End Select
      strTEMP = ""
      
      pData(CONST_DO_DATE) = UserDateToThai(GetParam(sData, lcols, bEOF), True)
      pData(CONST_F122_ID) = GetParam(sData, lcols, bEOF)
      pData(CONST_F128_ID_1) = GetParam(sData, lcols, bEOF)
      pData(CONST_F128_ID_2) = GetParam(sData, lcols, bEOF)
      
      If pData(CONST_DOH_NO) <> "" Then
         pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO))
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
   Dim sF104No As String
   Dim sF104NoLike As String
   Dim sF020No As String
   Dim sF020NoLike As String
   Dim sReqStatus As String
   
   AddVariable = False

   sF104No = ReplaceStarWithPercent(Trim$(txtF104No.Text), sF104NoLike)
   sF020No = ReplaceStarWithPercent(Trim$(txtF020No.Text), sF020NoLike)

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Trim$(mskOrgCode.Text) <> gConstOrgFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FROM", Replace(Trim(mskOrgCode.Text), "-", "")) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCodeTo.Text) <> gConstOrgFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", Replace(Trim(mskOrgCodeTo.Text), "-", "")) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskMachineNo.Text) <> mConstMachineFormat Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", Replace(Trim(mskMachineNo.Text), "-", "")) Then GoTo BEFORE_EXIT
   End If

   If Len(Trim$(txtF104No.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sF104No) Then GoTo BEFORE_EXIT
   End If

   If Len(Trim$(txtF020No.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "F020_NO", sF020No) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "DOC_NO_LIKE", sF104NoLike) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F020_NO_LIKE", sF020NoLike) Then GoTo BEFORE_EXIT

   If Len(Trim$(cboProcess.Text)) > 0 Then
      Select Case Trim$(cboProcess.Text)
         Case REQ_STATUS_A: sReqStatus = "A"
         Case REQ_STATUS_C: sReqStatus = "C"
         Case REQ_STATUS_O: sReqStatus = "O"
         Case REQ_STATUS_Q: sReqStatus = "Q"
         Case REQ_STATUS_R: sReqStatus = "R"
         Case REQ_STATUS_V: sReqStatus = "V"
         Case REQ_STATUS_X: sReqStatus = "X"
      End Select
      If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", sReqStatus) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If (Trim$(mskDate(0).Text) <> gConstMskDate) And (Trim$(mskDate(1).Text) = gConstMskDate) Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
   End If
   
   If (Trim$(mskDate(0).Text) <> gConstMskDate) And (Trim$(mskDate(1).Text) <> gConstMskDate) Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TO_DATE", DateDMY2YMD(Trim$(mskDate(1).Text))) Then GoTo BEFORE_EXIT
   End If
      
   'If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
      
   AddVariable = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVariable")
   Err.Raise gErrhandler.LastErrNo, "AddVariable", gErrhandler.LastErrMsg
End Function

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

Private Sub txtF020No_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF020No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF104No_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF104No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

