VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS362 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   21
      Top             =   6675
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   17
      Top             =   6675
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   22
      Top             =   -90
      Width           =   11535
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1905
         Left            =   90
         TabIndex        =   25
         Top             =   150
         Width           =   11340
         Begin VB.ComboBox cboStep 
            Height          =   315
            ItemData        =   "frmACCS362.frx":0000
            Left            =   1650
            List            =   "frmACCS362.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   1380
            Width           =   1605
         End
         Begin EMS.SmartTextBox txtRCPNo 
            Height          =   315
            Index           =   0
            Left            =   1650
            TabIndex        =   9
            Top             =   990
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   2
            Left            =   7245
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   990
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   3
            Left            =   9255
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   990
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   6060
            TabIndex        =   10
            Top             =   990
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   3
            Left            =   8070
            TabIndex        =   12
            Top             =   990
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9780
            TabIndex        =   16
            Top             =   780
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9780
            TabIndex        =   15
            Top             =   285
            Width           =   1335
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   7245
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   9255
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2415
            TabIndex        =   1
            Top             =   240
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2835
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   255
            Width           =   4965
            _ExtentX        =   8758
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
         Begin MSMask.MaskEdBox mskOrgId 
            Height          =   315
            Left            =   1650
            TabIndex        =   0
            Top             =   255
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   6060
            TabIndex        =   5
            Top             =   630
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   8070
            TabIndex        =   7
            Top             =   630
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtChequeNo 
            Height          =   315
            Index           =   0
            Left            =   1650
            TabIndex        =   3
            Top             =   630
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   8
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
         Begin EMS.SmartTextBox txtChequeNo 
            Height          =   315
            Index           =   1
            Left            =   3660
            TabIndex        =   4
            Top             =   630
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   8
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
         Begin VB.Label lblReceiveDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับเช็ค"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5100
            TabIndex        =   34
            Top             =   1050
            Width           =   870
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   7740
            TabIndex        =   33
            Top             =   1050
            Width           =   240
         End
         Begin VB.Label lblReceipt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบเสร็จรับเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   90
            TabIndex        =   32
            Top             =   1020
            Width           =   1455
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3180
            TabIndex        =   31
            Top             =   660
            Width           =   375
         End
         Begin VB.Label lblChequeNo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เช็ค"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   705
            TabIndex        =   30
            Top             =   660
            Width           =   825
         End
         Begin VB.Label lblChequeDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เช็ค"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5370
            TabIndex        =   29
            Top             =   660
            Width           =   600
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   7740
            TabIndex        =   28
            Top             =   660
            Width           =   240
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   810
            TabIndex        =   27
            Top             =   300
            Width           =   720
         End
         Begin VB.Label lblStep 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นตอน "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   750
            TabIndex        =   26
            Top             =   1440
            Width           =   840
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   4575
         Left            =   60
         TabIndex        =   23
         Top             =   2040
         Width           =   11445
         Begin GridEX20.GridEX grdEX 
            Height          =   4515
            Left            =   30
            TabIndex        =   24
            Top             =   30
            Width           =   11340
            _ExtentX        =   20003
            _ExtentY        =   7964
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmACCS362.frx":0004
            FormatStyle(2)  =   "frmACCS362.frx":0160
            FormatStyle(3)  =   "frmACCS362.frx":0210
            FormatStyle(4)  =   "frmACCS362.frx":02E8
            FormatStyle(5)  =   "frmACCS362.frx":03A0
            FormatStyle(6)  =   "frmACCS362.frx":0480
            FormatStyle(7)  =   "frmACCS362.frx":04A0
            ImageCount      =   0
            PrinterProperties=   "frmACCS362.frx":0554
         End
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   1620
      TabIndex        =   35
      Top             =   6560
      Width           =   6765
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   180
         Width           =   1035
      End
      Begin VB.CommandButton cmdExport 
         Caption         =   "..."
         Height          =   315
         Left            =   6270
         TabIndex        =   20
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1260
         TabIndex        =   19
         Top             =   150
         Width           =   4920
         _ExtentX        =   8678
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8610
      Top             =   6630
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      FileName        =   "15"
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS362"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS362"
Private Const SCREEN_ID = "ACCS362"
Private Const TITLE_NAME = "สืบค้นข้อมูลรายการรับเช็ค"
Private CountAct As Long
Private Const FilterPic = "Text (*.txt)|*.txt"
Private Const CALEND = "CALENDAR"

Private Const CA_INDEX_FROM As Integer = 0
Private Const CA_INDEX_TO As Integer = 1

Private Const CA_CHEQUE_DATE_FROM As Integer = 0
Private Const CA_CHEQUE_DATE_TO As Integer = 1
Private Const CA_RECEIVE_DATE_FROM As Integer = 2
Private Const CA_RECEIVE_DATE_TO As Integer = 3

Private sCode As String
Private sSubCode As String
'GRID1
Private Enum COL
   RECEIVE_DATE = 0
   CHEQUE_NO
   BANK_NAME
   BRANCH
   CHEQUE_DATE
   CHEQUE_AMT
   RCP_no
   STEP_NAME
   DEPOSIT_DATE
   DEPOSIT_DETAIL
   DEP_BOOK_BANK_NO
   DEP_BOOK_BANK_NAME
   DEP_BRANCH_NAME
   DEP_BANK_NAME
   count
End Enum
'Data to call service
Private mORG_ID As String
Private mCHEQUE_NO_FROM As String
Private mCHEQUE_NO_TO As String
Private mCHEQUE_DATE_FROM As String
Private mCHEQUE_DATE_TO As String
Private mRECEIVE_DATE_FROM As String
Private mRECEIVE_DATE_TO As String
Private mRCP_NO As String

Private mSearch_Org_id As String
Private mSTEP_CODE As Integer

Private icol As Long

Private mClsOrg As clsOrg
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Dim blnEOF As Boolean

Private Sub cboStep_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStep_Click")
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

   If chkToFile.value = Checked Then
      Call SetLoadFrame(True, True)
'      cmdExport(6).Enabled = True
'      txtToFile.Locked = False
'      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      Call SetLoadFrame(True, False)
'      cmdExport(6).Enabled = False
'      txtToFile.Text = ""
'      txtToFile.Locked = True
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

Private Sub cmdCalen_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate.Item(index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Item(index).Enabled Then mskDate.Item(index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExport_Click()
On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgId, txtOrgName, mClsOrg)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   
   Dim mErrCode As Long
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEx
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   cls.set_CONDITION = "หน่วยงาน : " & mClsOrg.ORG_FULLCODE & " " & mClsOrg.ORG_NAME & _
                        IIf(Len(Trim$(txtChequeNo(0).Text)) <> 0, " เลขที่เช็ค : " & txtChequeNo(0).Text, "") & _
                        IIf(txtChequeNo(0).Text <> txtChequeNo(1).Text, " - " & txtChequeNo(1).Text, "") & _
                        IIf(mskDate(0).Text <> gConstMskDate, " วันที่เช็ค : " & mskDate(0).Text, "") & _
                        IIf(mskDate(1).Text <> mskDate(0).Text, " - " & mskDate(1).Text, "") & _
                        IIf(Len(Trim$(txtRCPNo(0).Text)) <> 0, " เลขที่ใบเสร็จรับเงิน : " & txtRCPNo(0).Text, "") & _
                        IIf(mskDate(2).Text <> gConstMskDate, " วันที่รับเช็ค : " & mskDate(2).Text, "") & _
                        IIf(mskDate(2).Text <> mskDate(3).Text, " - " & mskDate(3).Text, "") & _
                        IIf(cboStep.Text <> "", " ขั้นตอน : " & cboStep.Text, "")

   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
      Call ClearGrid
      GoTo BEFORE_EXIT:
   End If
   
   If Not LoadData() Then
      Call ClearData
      Call ClearControlPrint
   Else
      mLock.UnlockUI
      mCGridEx.Grid.SetFocus
      cmdPrint.Enabled = True
'      cmdExport(6).Enabled = True
'      chkToFile.value = False
'      txtToFile.Text = ""
'      txtToFile.Locked = True
'      Frame2.Enabled = True
      Call SetLoadFrame(True, False)

      Call ClearData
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
  
BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mClsOrg = New clsOrg
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call initGrid

   cmdCalen(0).Picture = LoadResPicture(CALEND, 0)
   cmdCalen(1).Picture = LoadResPicture(CALEND, 0)
   cmdCalen(2).Picture = LoadResPicture(CALEND, 0)
   cmdCalen(3).Picture = LoadResPicture(CALEND, 0)
   
   Call ClearData
   Call ClearControlPrint
   If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
      mskOrgId.Enabled = True
      cmdFind.Enabled = True
   Else
      mskOrgId.Enabled = False
      cmdFind.Enabled = False
   End If
   mClsOrg.ORG_ID = gUser.ORG_ID
   mskOrgId.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   txtOrgName.Enabled = False
   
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

Private Sub DoExit()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdEX, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับเช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ธนาคาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สาขา", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สั่งจ่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงใบเสร็จรับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่นำฝาก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "บัญชีที่นำฝาก", 5, jgexAlignLeft)
   m_TotalWidth = 30
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.count)
   Call mCGridEx.InitObject(grdEX, mCArray, , False)
   

'   grdEX.Columns(COL.RECEIVE_DATE + 1).Width = 1155
'   grdEX.Columns(COL.CHEQUE_NO + 1).Width = 1440
'   grdEX.Columns(COL.BANK_NAME + 1).Width = 2925
'   grdEX.Columns(COL.BRANCH + 1).Width = 1995
'   grdEX.Columns(COL.CHEQUE_DATE + 1).Width = 1245
'   grdEX.Columns(COL.CHEQUE_AMT + 1).Width = 1650
'   grdEX.Columns(COL.RCP_no + 1).Width = 1740
'   grdEX.Columns(COL.STEP_NAME + 1).Width = 1155
'   grdEX.Columns(COL.DEPOSIT_DATE + 1).Width = 1065
'   grdEX.Columns(COL.DEPOSIT_DETAIL + 1).Width = 7770


   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   Call AddData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim enErrorType As Enum_ErrorType
   
   ValidateData = False
   
   If Not AccValidate_Org_Ex(mskOrgId, txtOrgName, lblOrg.Caption, True, mClsOrg) Then
      mLock.UnlockUI
      If mskOrgId.Visible = True And mskOrgId.Enabled = True Then
         mskOrgId.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      mskOrgId.Text = mClsOrg.ORG_FULLCODE
      txtOrgName.Text = mClsOrg.ORG_NAME
   End If
     
   If Not AccValidate_Lengh(txtChequeNo(CA_INDEX_FROM).Text, "เลขที่เช็ค (จาก) ", 7, 8, False, True) Then
      mLock.UnlockUI
      If txtChequeNo(CA_INDEX_FROM).Enabled Then
         txtChequeNo(CA_INDEX_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtChequeNo(CA_INDEX_TO).Text, "เลขที่เช็ค (ถึง) ", 7, 8, False, True) Then
      mLock.UnlockUI
      If txtChequeNo(CA_INDEX_TO).Enabled Then
         txtChequeNo(CA_INDEX_TO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
     
   If Not AccValidate_TextBox_FromTo(txtChequeNo(CA_INDEX_FROM), txtChequeNo(CA_INDEX_TO), lblChequeNo.Caption & " (จาก)", lblChequeNo.Caption & " (ถึง)", False, False, TextBoxStyle_String, enErrorType) Then
      mLock.UnlockUI
      Select Case enErrorType
         Case ERR_TYPE_FROM
            If txtChequeNo(CA_INDEX_FROM).Enabled Then
               txtChequeNo(CA_INDEX_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If txtChequeNo(CA_INDEX_TO).Enabled Then
               txtChequeNo(CA_INDEX_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
     
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_CHEQUE_DATE_FROM), mskDate(CA_CHEQUE_DATE_TO), lblChequeDate.Caption & " (จาก)", lblChequeDate.Caption & " (ถึง)", False, False, False, enErrorType) Then
      mLock.UnlockUI
      Select Case enErrorType
         Case ERR_TYPE_FROM
            If mskDate(CA_CHEQUE_DATE_FROM).Enabled Then
               mskDate(CA_CHEQUE_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_CHEQUE_DATE_TO).Enabled Then
               mskDate(CA_CHEQUE_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRCPNo(CA_INDEX_FROM).Text, lblReceipt.Caption, 0, txtRCPNo(CA_INDEX_FROM).MaxLength, False, True) Then
      MsgBox GetMsg(Invalid_Lenght, lblReceipt.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtRCPNo(CA_INDEX_FROM).Enabled Then
         txtRCPNo(CA_INDEX_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_RECEIVE_DATE_FROM), mskDate(CA_RECEIVE_DATE_TO), lblReceiveDate.Caption & " (จาก)", lblReceiveDate.Caption & " (ถึง)", False, False, False, enErrorType) Then
      mLock.UnlockUI
      Select Case enErrorType
         Case ERR_TYPE_FROM
            If mskDate(CA_RECEIVE_DATE_FROM).Enabled Then
               mskDate(CA_RECEIVE_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_RECEIVE_DATE_TO).Enabled Then
               mskDate(CA_RECEIVE_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sOrgName As String
   LoadData = False
   mCArray.Clear
    
   If Not Trim$(txtChequeNo(0).Text) = "" Then mCHEQUE_NO_FROM = txtChequeNo(0).Text
   If Not Trim$(txtChequeNo(1).Text) = "" Then mCHEQUE_NO_TO = txtChequeNo(1).Text
   
   mCHEQUE_DATE_FROM = DateDMY2YMD(Trim$(mskDate(0).Text))
   mCHEQUE_DATE_TO = DateDMY2YMD(Trim$(mskDate(1).Text))
   
   mRECEIVE_DATE_FROM = DateDMY2YMD(Trim$(mskDate(CA_RECEIVE_DATE_FROM).Text))
   mRECEIVE_DATE_TO = DateDMY2YMD(Trim$(mskDate(CA_RECEIVE_DATE_TO).Text))
   
   If Not Trim$(txtRCPNo(0).Text) = "" Then mRCP_NO = txtRCPNo(0).Text
   
   mSTEP_CODE = cboStep.listindex + 1
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_FROM", mCHEQUE_NO_FROM) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_TO", mCHEQUE_NO_TO) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_FROM", mCHEQUE_DATE_FROM) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_TO", mCHEQUE_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE_FROM", mRECEIVE_DATE_FROM) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE_TO", mRECEIVE_DATE_TO) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", mRCP_NO) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STEP_CODE", mSTEP_CODE) Then: GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A3_SrhRevenueCheque", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
      sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
      
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT
   
   If mCArray.ItemCount > 0 Then: mCArray.Clear
      
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
      
 
   Call cls.SetValue(COL.RECEIVE_DATE, "RECEIVE_DATE")
   Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.BANK_NAME, "BANK_NAME")
   Call cls.SetValue(COL.BRANCH, "BRANCH")
   Call cls.SetValue(COL.CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(COL.CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(COL.RCP_no, "RCP_NO")
   Call cls.SetValue(COL.STEP_NAME, "STEP_NAME")
   Call cls.SetValue(COL.DEPOSIT_DATE, "DEPOSIT_DATE")
   Call cls.SetValue(COL.DEP_BOOK_BANK_NO, "DEP_BOOK_BANK_NO")
   Call cls.SetValue(COL.DEP_BOOK_BANK_NAME, "DEP_BOOK_BANK_NAME")
   Call cls.SetValue(COL.DEP_BRANCH_NAME, "DEP_BRANCH_NAME")
   Call cls.SetValue(COL.DEP_BANK_NAME, "DEP_BANK_NAME")
   

   For i = 0 To RowCount - 1
      ReDim pData(COL.count - 1) As String
      pData(COL.RECEIVE_DATE) = ThaiDate(cls.GetValue(COL.RECEIVE_DATE))
      pData(COL.CHEQUE_NO) = cls.GetValue(COL.CHEQUE_NO)
      pData(COL.BANK_NAME) = cls.GetValue(COL.BANK_NAME)
      pData(COL.BRANCH) = cls.GetValue(COL.BRANCH)
      pData(COL.CHEQUE_DATE) = ThaiDate(cls.GetValue(COL.CHEQUE_DATE))
      pData(COL.CHEQUE_AMT) = Format_Number(cls.GetValue(COL.CHEQUE_AMT))
      pData(COL.RCP_no) = cls.GetValue(COL.RCP_no)
      pData(COL.STEP_NAME) = cls.GetValue(COL.STEP_NAME)
      pData(COL.DEPOSIT_DATE) = ThaiDate(cls.GetValue(COL.DEPOSIT_DATE))
      pData(COL.DEP_BOOK_BANK_NO) = cls.GetValue(COL.DEP_BOOK_BANK_NO)
      pData(COL.DEP_BOOK_BANK_NAME) = cls.GetValue(COL.DEP_BOOK_BANK_NAME)
      pData(COL.DEP_BRANCH_NAME) = cls.GetValue(COL.DEP_BRANCH_NAME)
      pData(COL.DEP_BANK_NAME) = cls.GetValue(COL.DEP_BANK_NAME)
      If pData(COL.DEPOSIT_DATE) <> "" Then
         pData(COL.DEPOSIT_DETAIL) = IIf(Len(Trim$((pData(COL.DEP_BOOK_BANK_NO)))) > 0, "เลขที่บัญชี " & pData(COL.DEP_BOOK_BANK_NO) & " ", "") & _
                                    IIf(Len(Trim$(pData(COL.DEP_BOOK_BANK_NAME))) > 0, "ชื่อบัญชี " & pData(COL.DEP_BOOK_BANK_NAME) & " ", "") & _
                                    IIf(Len(Trim$(pData(COL.DEP_BANK_NAME))) > 0, "ธนาคาร " & pData(COL.DEP_BANK_NAME) & " ", "") & _
                                    IIf(Len(Trim$(pData(COL.DEP_BRANCH_NAME))) > 0, "สาขา " & pData(COL.DEP_BRANCH_NAME) & " ", "")
      End If
      
      mCArray.Add pData
   Next i
   
   
   LoadData = True


BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "InsertCheque", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmACCS362 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If gUser.ORG_CENTER <> gOrgCenter.Org_Center_Y_Code Then
         If obj.name <> "mskOrgId" And obj.name <> "txtOrgName" Then
            Call ClearControlData(obj)
         End If
      Else
         Call ClearControlData(obj)
      End If
   Next obj
   
   Call ClearGrid
   Call ClearData
   Call ClearControlPrint
   
   mLock.UnlockUI
   If mskOrgId.Enabled Then
      mskOrgId.SetFocus
   Else
      txtChequeNo(0).SetFocus
   End If
   cboStep.listindex = 3
   

   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "InsertCheque", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
   If gUser.ORG_CENTER <> gOrgCenter.Org_Center_Y_Code Then
      If Not mORG_ID = "" Then mORG_ID = ""
   End If
   If Not mCHEQUE_NO_FROM = "" Then mCHEQUE_NO_FROM = ""
   If Not mCHEQUE_NO_TO = "" Then mCHEQUE_NO_TO = ""
   If Not mCHEQUE_DATE_FROM = "" Then mCHEQUE_DATE_FROM = ""
   If Not mCHEQUE_DATE_TO = "" Then mCHEQUE_DATE_TO = ""
   If Not mRECEIVE_DATE_FROM = "" Then mRECEIVE_DATE_FROM = ""
   If Not mRECEIVE_DATE_TO = "" Then mRECEIVE_DATE_TO = ""
   If Not mRCP_NO = "" Then mRCP_NO = ""

End Sub

Private Sub SetLoadFrame(pEnable As Boolean, pCheck As Boolean)
   chkToFile.Enabled = pEnable
   If Not pEnable Then
      chkToFile.value = pEnable
   End If
   cmdExport.Enabled = pCheck
   'txtToFile.Enabled = pCheck
   txtToFile.Locked = Not pCheck
   If pCheck Then
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      txtToFile.Text = ""
   End If
End Sub

Private Sub ClearControlPrint()
   
   cmdPrint.Enabled = False
   Call SetLoadFrame(False, False)
'   cmdExport.Enabled = False
'   chkToFile.value = False
'   txtToFile.Text = ""
'   txtToFile.Locked = True
'   Frame2.Enabled = False
   
End Sub

Private Sub AddData()
'เติมข้อมูลใส่ cboStep
   cboStep.AddItem ("รับชำระ")
   cboStep.AddItem ("นำฝากธนาคาร")
   cboStep.AddItem ("นำส่ง")
   cboStep.AddItem ("ทั้งหมด")
   
   cboStep.listindex = 3

End Sub
Private Sub txtBoxHilight_GotFocus(txtbx As SmartTextBox)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightTextBox(txtbx)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBoxHilight_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(index))
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgId_Change()
On Error GoTo ErrHandle
   txtOrgName.Text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   txtToFile.Text = ""
   cmdPrint.Enabled = False
   chkToFile.value = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgId_GotFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskOrgId)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgId_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not Trim$(mskOrgId) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrgId) Then
         mskOrgId.Text = mClsOrg.ORG_FULLCODE
         txtOrgName.Text = mClsOrg.ORG_NAME
      Else
         mskOrgId.Text = gConstOrgFormat
         mLock.UnlockUI
         mskOrgId.SetFocus
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
End Sub

Private Sub txtChequeNo_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRCPNo_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRCPNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
