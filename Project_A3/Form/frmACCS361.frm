VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS361 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   Enabled         =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   1560
      TabIndex        =   32
      Top             =   6480
      Width           =   6765
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1200
         TabIndex        =   35
         Top             =   150
         Width           =   4965
         _ExtentX        =   8758
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   345
         Left            =   6210
         TabIndex        =   34
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   345
         Left            =   90
         TabIndex        =   33
         Top             =   150
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   17
      Top             =   6615
      Width           =   1455
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10335
      TabIndex        =   18
      Top             =   6615
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   0
      TabIndex        =   19
      Top             =   -90
      Width           =   11670
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2145
         Left            =   90
         TabIndex        =   20
         Top             =   120
         Width           =   11460
         Begin VB.ComboBox cboWork_Step 
            Height          =   315
            Left            =   1650
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   1740
            Width           =   3675
         End
         Begin VB.ComboBox cboReq_Type 
            Height          =   315
            Left            =   6225
            Style           =   2  'Dropdown List
            TabIndex        =   12
            Top             =   1380
            Width           =   1605
         End
         Begin VB.CommandButton cmdCancel 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9960
            TabIndex        =   15
            Top             =   660
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9960
            TabIndex        =   14
            Top             =   240
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtReq_amt_to 
            Height          =   315
            Left            =   3675
            TabIndex        =   11
            Top             =   1380
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtReq_amt_from 
            Height          =   315
            Left            =   1650
            TabIndex        =   10
            Top             =   1380
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
            Index           =   0
            Left            =   2835
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   4845
            Style           =   1  'Graphical
            TabIndex        =   6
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
            Top             =   240
            Width           =   6915
            _ExtentX        =   12197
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
         Begin MSMask.MaskEdBox mskOrg 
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
            Left            =   1650
            TabIndex        =   3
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
            Left            =   3600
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
         Begin EMS.SmartTextBox txtReq_no_from 
            Height          =   315
            Left            =   6225
            TabIndex        =   7
            Top             =   630
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin EMS.SmartTextBox txtReq_no_to 
            Height          =   315
            Left            =   8190
            TabIndex        =   8
            Top             =   630
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin EMS.SmartTextBox txtRef_doc_no 
            Height          =   315
            Left            =   1650
            TabIndex        =   9
            Top             =   1020
            Width           =   3615
            _ExtentX        =   6376
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3195
            TabIndex        =   31
            Top             =   1410
            Width           =   375
         End
         Begin VB.Label lblReq_amt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินขอเบิก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   210
            TabIndex        =   30
            Top             =   1410
            Width           =   1335
         End
         Begin VB.Label lblRef_doc_D 
            BackColor       =   &H00FFFFFF&
            Caption         =   "(เลขที่ พ.1-28, เลขที่ใบสำคัญจ่าย, เลขที่บันทึกขอถอนคืนเงินฯ)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5415
            TabIndex        =   29
            Top             =   1050
            Width           =   5565
         End
         Begin VB.Label lblRef_doc 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสารอ้างอิง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   270
            TabIndex        =   28
            Top             =   1050
            Width           =   1275
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7860
            TabIndex        =   27
            Top             =   660
            Width           =   225
         End
         Begin VB.Label lblReq_no 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ฎีกา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5415
            TabIndex        =   26
            Top             =   660
            Width           =   645
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   720
            TabIndex        =   25
            Top             =   630
            Width           =   810
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   3090
            TabIndex        =   24
            Top             =   630
            Width           =   420
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   810
            TabIndex        =   23
            Top             =   255
            Width           =   720
         End
         Begin VB.Label lblWork_Step 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นตอน "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   735
            TabIndex        =   22
            Top             =   1740
            Width           =   840
         End
         Begin VB.Label lblReq_Type 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภท "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5460
            TabIndex        =   21
            Top             =   1410
            Width           =   600
         End
      End
      Begin GridEX20.GridEX grdEX 
         Height          =   4215
         Left            =   90
         TabIndex        =   16
         Top             =   2280
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   7435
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
         FormatStyle(1)  =   "frmACCS361.frx":0000
         FormatStyle(2)  =   "frmACCS361.frx":015C
         FormatStyle(3)  =   "frmACCS361.frx":020C
         FormatStyle(4)  =   "frmACCS361.frx":02C0
         FormatStyle(5)  =   "frmACCS361.frx":0398
         FormatStyle(6)  =   "frmACCS361.frx":0450
         FormatStyle(7)  =   "frmACCS361.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS361.frx":0550
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   9570
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS361"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS361"
Private Const SCREEN_ID = "ACCS361"
Private Const TITLE_NAME = "สืบค้นข้อมูลขอเบิกเงิน"
Private CountAct As Long
Private Const FilterPic = "Text (*.txt)|*.txt"
Private Const CA_INDEX_FROM As Integer = 0
Private Const CA_INDEX_TO As Integer = 1

Private mClsReport As clsReport
'GRID1
Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private sOrgCode As String
Private sOrgID As String
Private sOrgName As String

Private Enum COL
   REQ_NO = 0
   req_date
   REF_DOC_NO
   REQ_NAME
   DOC_AMT
   REQ_AMT
   Req_Type
   WORK_STEP
   Remark
   count
End Enum

Private mClsOrg As clsOrg
Dim blnEOF As Boolean

Private Sub cboReq_Type_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReq_Type_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReq_Type_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReq_Type_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboWork_Step_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboWork_Step_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboWork_Step_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboWork_Step_Click")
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
'      cmdToFile.Enabled = True
'      txtToFile.Locked = False
'      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      Call SetLoadFrame(True, False)
'      cmdToFile.Enabled = True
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

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate.Item(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Item(Index).Enabled Then mskDate.Item(Index).SetFocus

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   If gUser.ORG_CENTER <> "Y" Then
      mskOrg.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
      txtOrgName.Text = gUser.ORG_NAME
   End If
   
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
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next obj
    cboReq_Type.listindex = 2
    cboWork_Step.listindex = 6
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False

   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg)
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   cls.ColumnAdjust = "|||||||0.925|0.925|"
   cls.set_CONDITION = "หน่วยงาน : " & mClsOrg.ORG_FULLCODE & " " & mClsOrg.ORG_NAME & _
                        IIf(mskDate(0).Text <> gConstMskDate, ", วันที่ : " & mskDate(0).Text, "") & _
                        IIf(mskDate(1).Text <> mskDate(0).Text, " - " & mskDate(1).Text, "") & _
                        IIf(Len(Trim$(txtReq_no_from.Text)) <> 0, ", เลขที่ฎีกา : " & txtReq_no_from.Text, "") & _
                        IIf(txtReq_no_from.Text <> txtReq_no_to.Text, " - " & txtReq_no_to.Text, "") & _
                        IIf(Len(Trim$(txtRef_doc_no.Text)) <> 0, ", เลขที่เอกสารอ้างอิง : " & txtRef_doc_no.Text, "") & _
                        IIf(Len(Trim$(txtReq_amt_from.Text)) <> 0, ", จำนวนเงินขอเบิก : " & txtReq_amt_from.Text, "") & _
                        IIf(txtReq_amt_from.Text <> txtReq_amt_to.Text, " - " & txtReq_amt_to.Text, "") & vbNewLine & _
                        IIf(cboReq_Type.Text <> "", ", ประเภท : " & cboReq_Type.Text, "") & _
                        IIf(cboWork_Step.Text <> "", ", ขั้นตอน : " & cboWork_Step.Text, "")
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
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
   
   If Not ValidateData Then GoTo BEFORE_EXIT


   If LoadData() Then
      Call SetLoadFrame(True, False)
      cmdPrint.Enabled = True

'      Frame2.Enabled = True
'      cmdPrint.Enabled = True
'      chkToFile.Enabled = True
'
   Else
      mCArray.Clear
      mCGridEX.Rebind
      Call SetLoadFrame(False, False)
      cmdPrint.Enabled = False
      GoTo BEFORE_EXIT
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
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mClsOrg = New clsOrg
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadComboData
   
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
   
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   
   mClsOrg.ORG_ID = gUser.ORG_ID
   txtOrgName.Text = gUser.ORG_NAME
   mskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   
   If gUser.ORG_CENTER <> "Y" Then
      mskOrg.Enabled = False
      cmdFind.Enabled = False
   End If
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
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdEX, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ฎีกา", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ขอเบิก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ขอเบิก", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินขอเบิก", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)

   m_TotalWidth = 30
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.count)
   Call mCGridEX.InitObject(grdEX, mCArray, , False)
   

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetLoadFrame(pEnable As Boolean, pCheck As Boolean)
   chkToFile.Enabled = pEnable
   If Not pEnable Then
      chkToFile.value = pEnable
   End If
   cmdToFile.Enabled = pCheck
   txtToFile.Locked = Not pCheck
   If pCheck Then
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      txtToFile.Text = ""
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim enErrType As Enum_ErrorType
   ValidateData = False
   
   If Not AccValidate_Org_Ex(mskOrg, txtOrgName, lblOrg.Caption, True, mClsOrg) Then
      mLock.UnlockUI
      If mskOrg.Visible = True And mskOrg.Enabled = True Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      mskOrg.Text = mClsOrg.ORG_FULLCODE
      txtOrgName.Text = mClsOrg.ORG_NAME
   End If
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_INDEX_FROM), mskDate(CA_INDEX_TO), lblDate.Caption & " (จาก)", lblDate.Caption & " (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_INDEX_FROM).Enabled Then
               mskDate(CA_INDEX_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_INDEX_TO).Enabled Then
               mskDate(CA_INDEX_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtReq_no_from, txtReq_no_to, lblReq_no.Caption & "(จาก)", lblReq_no.Caption & "(ถึง)", , , TextBoxStyle_String) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtReq_no_from.Enabled Then
               txtReq_no_from.SetFocus
            End If
         Case ERR_TYPE_TO
            If txtReq_no_to.Enabled Then
               txtReq_no_to.SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtReq_amt_from, txtReq_amt_to, lblReq_amt.Caption & " (จาก)", lblReq_amt.Caption & " (ถึง)", False, False, TextBoxStyle_Number, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtReq_amt_from.Enabled Then
               txtReq_amt_from.SetFocus
            End If
         Case ERR_TYPE_TO
            If txtReq_amt_to.Enabled Then
               txtReq_amt_to.SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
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
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim retCode As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

   LoadData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "REQ_DATE_FROM", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO_FROM", txtReq_no_from.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO_TO", txtReq_no_to.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", txtRef_doc_no.Text) Then GoTo BEFORE_EXIT
   If Trim$(txtReq_amt_from.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REQ_AMT_FROM", UnFormat_Number(txtReq_amt_from.Text)) Then GoTo BEFORE_EXIT
   End If
   If UnFormat_Number(txtReq_amt_to.Text) <> UnFormat_Number(0) Then
      If Not SASDAddVar(gSaSc, pSASD, "REQ _AMT_TO", UnFormat_Number(txtReq_amt_to.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboReq_Type.Text) <> "" Then
      If Trim$(cboReq_Type.Text) = "เบิกจ่ายตรงฯ" Then
         If Not SASDAddVar(gSaSc, pSASD, "REQ_TYPE", "1") Then GoTo BEFORE_EXIT
      End If
      If Trim$(cboReq_Type.Text) = "เบิกจ่ายผ่านฯ" Then
         If Not SASDAddVar(gSaSc, pSASD, "REQ_TYPE", "2") Then GoTo BEFORE_EXIT
      End If
      If Trim$(cboReq_Type.Text) = "ทั้งหมด" Then
         If Not SASDAddVar(gSaSc, pSASD, "REQ_TYPE", "") Then GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(cboWork_Step.Text) <> "" Then
      If Trim$(cboWork_Step.Text) = "บันทึกข้อมูล" Then
         If Not SASDAddVar(gSaSc, pSASD, "WORK_STEP", "1") Then GoTo BEFORE_EXIT
      End If
      If Trim$(cboWork_Step.Text) = "บันทึกเลขที่อ้างอิง SAP R/3" Then
         If Not SASDAddVar(gSaSc, pSASD, "WORK_STEP", "2") Then GoTo BEFORE_EXIT
      End If
      If Trim$(cboWork_Step.Text) = "ได้รับเงินโอนเข้าบัญชีหน่วยงาน" Then
         If Not SASDAddVar(gSaSc, pSASD, "WORK_STEP", "3") Then GoTo BEFORE_EXIT
      End If
      If Trim$(cboWork_Step.Text) = "จ่ายเงินแล้ว" Then
         If Not SASDAddVar(gSaSc, pSASD, "WORK_STEP", "4") Then GoTo BEFORE_EXIT
      End If
      If Trim$(cboWork_Step.Text) = "จ่ายเงินแล้วยังไม่รับใบเสร็จ" Then
         If Not SASDAddVar(gSaSc, pSASD, "WORK_STEP", "5") Then GoTo BEFORE_EXIT
      End If
      If Trim$(cboWork_Step.Text) = "รับใบเสร็จจ่ายตรงฯ" Then
         If Not SASDAddVar(gSaSc, pSASD, "WORK_STEP", "6") Then GoTo BEFORE_EXIT
      End If
      If Trim$(cboWork_Step.Text) = "ทั้งหมด" Then
         If Not SASDAddVar(gSaSc, pSASD, "WORK_STEP", "7") Then GoTo BEFORE_EXIT
      End If
   End If


   If Not modUtil.CallService(gSaSc, "A3_SrhRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.req_date, "REQ_DATE")
   Call cls.SetValue(COL.REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COL.DOC_AMT, "DOC_AMT")
   Call cls.SetValue(COL.REQ_AMT, "REQ_AMT")
   Call cls.SetValue(COL.Req_Type, "REQ_TYPE")
   Call cls.SetValue(COL.WORK_STEP, "WORK_STEP")
   Call cls.SetValue(COL.Remark, "REMARK")

   mCArray.Clear
   ReDim pData(COL.count) As String
   For i = 0 To rowCount - 1
      pData(COL.REQ_NO) = cls.GetValue(COL.REQ_NO)
      pData(COL.req_date) = ThaiDate(cls.GetValue(COL.req_date))
      pData(COL.REF_DOC_NO) = cls.GetValue(COL.REF_DOC_NO)
      pData(COL.REQ_NAME) = cls.GetValue(COL.REQ_NAME)
      pData(COL.DOC_AMT) = Format_Number(cls.GetValue(COL.DOC_AMT))
      pData(COL.REQ_AMT) = Format_Number(cls.GetValue(COL.REQ_AMT))
      pData(COL.Req_Type) = cls.GetValue(COL.Req_Type)
      pData(COL.WORK_STEP) = getWorkStepDesc(cls.GetValue(COL.WORK_STEP))
      pData(COL.Remark) = cls.GetValue(COL.Remark)
      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadComboData() As Boolean
On Error GoTo ErrHandle

   LoadComboData = False

   cboReq_Type.AddItem ("เบิกจ่ายตรงฯ")
   cboReq_Type.AddItem ("เบิกจ่ายผ่านฯ")
   cboReq_Type.AddItem ("ทั้งหมด")
   cboReq_Type.listindex = 2
   cboWork_Step.AddItem ("บันทึกข้อมูล")
   cboWork_Step.AddItem ("บันทึกเลขที่อ้างอิง SAP R/3")
   cboWork_Step.AddItem ("ได้รับเงินโอนเข้าบัญชีหน่วยงาน")
   cboWork_Step.AddItem ("จ่ายเงินแล้ว")
   cboWork_Step.AddItem ("จ่ายเงินแล้วยังไม่รับใบเสร็จ")
   cboWork_Step.AddItem ("รับใบเสร็จจ่ายตรงฯ")
   cboWork_Step.AddItem ("ทั้งหมด")
   cboWork_Step.listindex = 6
   
   LoadComboData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   Err.Raise gErrhandler.LastErrNo, "LoadComboData", gErrhandler.LastErrMsg
End Function

Private Function getWorkStepDesc(pWorkStep As String) As String
   Dim desc As String
   Select Case pWorkStep
      Case "1"
         desc = "บันทึกข้อมูล"
      Case "2"
         desc = "บันทึกเลขที่อ้างอิง SAP R/3"
      Case "3"
         desc = "ได้รับเงินโอนเข้าบัญชีหน่วยงาน"
      Case "4"
         desc = "จ่ายเงินแล้ว"
      Case "5"
         desc = "จ่ายเงินแล้วยังไม่รับใบเสร็จ"
      Case "6"
         desc = "รับใบเสร็จจ่ายตรงฯ"
      Case "7"
         desc = "ทั้งหมด"
   End Select
   getWorkStepDesc = desc
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS361 = Nothing
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   txtOrgName.Text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrg)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not Trim$(mskOrg) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         txtOrgName.Text = mClsOrg.ORG_NAME
         mskOrg.Text = mClsOrg.ORG_FULLCODE
      Else
         mskOrg.Text = gConstOrgFormat
         mLock.UnlockUI
         mskOrg.SetFocus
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


Private Sub txtOrgName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRef_doc_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRef_doc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRef_doc_no_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRef_doc_no)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRef_doc_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReq_amt_from_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReq_amt_from_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReq_amt_from_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtReq_amt_from)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReq_amt_from_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReq_amt_to_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReq_amt_to_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReq_amt_to_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtReq_amt_to)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReq_amt_to_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReq_no_from_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
   
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReq_no_from_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReq_no_from_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtReq_no_from)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReq_no_from_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReq_no_to_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReq_no_to_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReq_no_to_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtReq_no_to)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReq_no_to_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
