VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS303 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   0
      TabIndex        =   41
      Top             =   6720
      Width           =   1965
   End
   Begin VB.CommandButton cmdRelease 
      Caption         =   "บันทึกโอนสิทธิเรียกร้องในเงินภาษีหัก ณ ที่จ่าย"
      Height          =   375
      Left            =   4800
      TabIndex        =   40
      Top             =   6705
      Width           =   3525
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์ใบรับรองภาษีฯ"
      Height          =   375
      Left            =   8370
      TabIndex        =   39
      Top             =   6705
      Width           =   1965
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   21
      Top             =   6705
      Width           =   1300
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   0
      TabIndex        =   24
      Top             =   -90
      Width           =   11715
      Begin VB.Frame fraLoaded 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกเลขที่อ้างอิง SAP R/3"
         Height          =   825
         Left            =   90
         TabIndex        =   32
         Top             =   4980
         Width           =   11505
         Begin VB.CheckBox chkLoaded 
            BackColor       =   &H00FFFFFF&
            Height          =   225
            Left            =   120
            TabIndex        =   11
            Top             =   330
            Width           =   585
         End
         Begin VB.CommandButton cmdSaveLoaded 
            Caption         =   "บันทึก"
            Height          =   315
            Left            =   10530
            TabIndex        =   15
            Top             =   285
            Width           =   855
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   7350
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   285
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   6225
            TabIndex        =   13
            Top             =   285
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSapR3No 
            Height          =   315
            Left            =   3450
            TabIndex        =   12
            Top             =   285
            Width           =   1905
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   9999999999
            MaxLength       =   10
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   -1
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
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   2
            Left            =   5775
            TabIndex        =   36
            Top             =   330
            Width           =   405
         End
         Begin VB.Label lblSapR3No 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสารที่ได้จากระบบ GFMIS"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1065
            TabIndex        =   33
            Top             =   330
            Width           =   2370
         End
      End
      Begin VB.Frame fraTransferred 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกวันที่ได้รับเงินจากคลัง"
         Height          =   825
         Left            =   90
         TabIndex        =   25
         Top             =   5820
         Width           =   11505
         Begin VB.CheckBox chkTransferred 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   120
            TabIndex        =   16
            Top             =   315
            Width           =   885
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   3
            Left            =   2580
            Style           =   1  'Graphical
            TabIndex        =   23
            Top             =   315
            Width           =   375
         End
         Begin VB.CommandButton cmdSaveTransferredAndCheque 
            Caption         =   "บันทึกและจัดทำเช็ค"
            Height          =   315
            Left            =   9840
            TabIndex        =   20
            Top             =   315
            Width           =   1545
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   3
            Left            =   1455
            TabIndex        =   17
            Top             =   315
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtReceiveBookNo 
            Height          =   315
            Left            =   5910
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   315
            Width           =   1905
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.CommandButton cmdSaveTransferred 
            Caption         =   "บันทึก"
            Height          =   315
            Left            =   8940
            TabIndex        =   19
            Top             =   315
            Width           =   855
         End
         Begin VB.Label lblReceiveBookNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่บัญชีเงินฝากธนาคาร "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4005
            TabIndex        =   34
            Top             =   375
            Width           =   1860
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   3
            Left            =   1080
            TabIndex        =   26
            Top             =   375
            Width           =   360
         End
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1605
         Left            =   90
         TabIndex        =   27
         Top             =   150
         Width           =   11505
         Begin VB.ComboBox cboRefNoOption 
            Height          =   315
            Left            =   6630
            Style           =   2  'Dropdown List
            TabIndex        =   8
            Top             =   1170
            Width           =   2775
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Left            =   2205
            TabIndex        =   1
            Top             =   330
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   315
            Left            =   9930
            TabIndex        =   9
            Top             =   375
            Width           =   1300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   4965
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   1170
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   2610
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   1170
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   315
            Left            =   9930
            TabIndex        =   10
            Top             =   720
            Width           =   1300
         End
         Begin EMS.SmartTextBox txtReqNoFrom 
            Height          =   315
            Left            =   1500
            TabIndex        =   3
            Top             =   750
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
            Height          =   315
            Index           =   0
            Left            =   1500
            TabIndex        =   4
            Top             =   1170
            Width           =   1095
            _ExtentX        =   1931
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
            Left            =   3840
            TabIndex        =   6
            Top             =   1170
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2610
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   345
            Width           =   6750
            _ExtentX        =   11906
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "สำนักเครื่องกลและสื่อสาร"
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
            Height          =   315
            Left            =   1515
            TabIndex        =   0
            Top             =   330
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtReqNoTo 
            Height          =   315
            Left            =   3825
            TabIndex        =   37
            Top             =   750
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
         Begin VB.Label lblReqNoTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3555
            TabIndex        =   38
            Top             =   750
            Width           =   180
         End
         Begin VB.Label lblRefNoOption 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   " สถานะเอกสาร"
            Height          =   195
            Left            =   5505
            TabIndex        =   35
            Top             =   1170
            Width           =   1035
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ขอเบิก"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   630
            TabIndex        =   31
            Top             =   1170
            Width           =   780
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   720
            TabIndex        =   30
            Top             =   330
            Width           =   690
         End
         Begin VB.Label lblReqNoFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ฎีกา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   765
            TabIndex        =   29
            Top             =   750
            Width           =   645
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงวันที่ "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   3240
            TabIndex        =   28
            Top             =   1170
            Width           =   540
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3075
         Left            =   120
         TabIndex        =   22
         Top             =   1860
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   5424
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS303.frx":0000
         FormatStyle(2)  =   "frmACCS303.frx":015C
         FormatStyle(3)  =   "frmACCS303.frx":020C
         FormatStyle(4)  =   "frmACCS303.frx":02C0
         FormatStyle(5)  =   "frmACCS303.frx":0398
         FormatStyle(6)  =   "frmACCS303.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmACCS303.frx":0530
      End
   End
End
Attribute VB_Name = "frmACCS303"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS303"
Private Const SCREEN_ID = "ACCS303"
Private Const TITLE_NAME = "บันทึกเลขที่อ้างอิงการขอเบิกเงิน"

Private Enum GCOL
   C_REQ_NO
   C_REQ_DATE
   C_REQ_NAME
   C_REQ_TYPE_DESC
   C_TOTAL_DOC_AMT
   C_TOTAL_REQ_AMT
   C_LOADED_DATE
   C_SAP_R3_NO
   C_TRANSFERRED_DATE
   C_RECEIVE_BOOK_NO
   C_REQ_ID
   C_CHEQUE_AMT
   C_PV_TYPE
   C_REQ_TYPE
   C_MONEY_RECEIVE_DATE
   C_REQ_PER_ID
   C_PV_ESTIMATE_FLAG
   C_TOTAL_TAX_AMT
   C_REF_TOTAL_TAX_AMT
   C_JOURNAL_DATE
   C_COUNT
End Enum

Private Enum GCOL_JR
   C_JR_JOURNAL_DESC
   C_JR_EF_TYPE
   C_JR_BUDGET_YEAR
   C_JR_ACC_ID
   C_JR_JR_FLAG
   C_JR_JR_AMT
   C_JR_COUNT
End Enum

Private Const CA_REQ_DATE_FROM = 0
Private Const CA_REQ_DATE_TO = 1
Private Const CA_LOADED_DATE = 2
Private Const CA_TRANSFERRED_DATE = 3

Private Const OPT_LOADED = 1
Private Const OPT_TRANSFERRED = 2

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mCArrayJournal As CgrdArray
Private mClsJournal As clsAccJournal

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL06
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   

Set frm = New frmACCL06
   Load frm
   frm.Show vbModal

  If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A105"
         frm2.P_DOC_ID = mCArray(grdData.Row, GCOL.C_REQ_ID)
         frm2.P_SERVICE_OPTION = frm.ServiceOption
         frm2.P_APP_CODE = "A3"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
   End If
 
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdPrint_Click()
   On Error GoTo ErrHandle
   Dim mErrCode As Long
   Dim rpt      As clsReport
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.Row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Dim mREQ_ID As String
   Dim mReqNo As String
   
   mREQ_ID = mCArray(grdData.Row, GCOL.C_REQ_ID)
   mReqNo = mCArray(grdData.Row, GCOL.C_REQ_NO)
   
   Load frmPreview
   Set rpt = New clsRptACCF302
   Call rpt.AddParam("1", "SRH_OPTION")
   Call rpt.AddParam(mREQ_ID, "REQ_ID")
   Call rpt.AddParam(mskOrgCode.tag, "ORG_ID")
   Call rpt.AddParam(mReqNo, "FROM_REQ_NO")
   Call rpt.AddParam(mReqNo, "TO_REQ_NO")
   Call rpt.AddParam("", "PRINT_COPY_ONLY")
          
   Set rpt.VSPrinter = frmPreview.mSVSP
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
      
   Call Openform_Child(frmPreview, frmMain.hWnd, True)
      
BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not rpt Is Nothing Then Set rpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRelease_Click()
On Error GoTo ErrHandle
   
   If grdData.Row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCS303_r
   Set frm = New frmACCS303_r
   
   frm.P_REQ_ID = mCArray(grdData.Row, GCOL.C_REQ_ID)
   frm.P_REQ_NO = mCArray(grdData.Row, GCOL.C_REQ_NO)
   frm.Show vbModal
   Call Unload(frmACCS303_r)
   
   Set frmACCS303_r = Nothing
   
'   If Not LoadData Then GoTo BEFORE_EXIT
'
'   MainMode = Ready
'   Call SetMode(Me, MainMode)
'   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRelease_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   cmdPrint.tag = "PRINT_F302"
   cmdRelease.tag = "SAVE_RELEASE"
   
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
   cmdRelease.Enabled = False
   cmdDetail.Visible = False
   cmdDetail.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListRequest Then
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearCondition
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveLoaded_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim intCurrentRow As Integer
   Dim strJournalDate As String
   Dim strJournalFlag As String
   
   If Not ValidateDetail(OPT_LOADED) Then
      GoTo BEFORE_EXIT
   End If

   strJournalFlag = SET_VALUE_FLAG_N

   If chkLoaded.value = CHK_TRUE Then
      If JournalStepFlag(mCArray(grdData.Row, GCOL.C_LOADED_DATE) _
         , mCArray(grdData.Row, GCOL.C_TRANSFERRED_DATE) _
         , mCArray(grdData.Row, GCOL.C_JOURNAL_DATE)) = REF_NO_TYPE_LOADED Then
         strJournalFlag = SET_VALUE_FLAG_Y
      End If

      If strJournalFlag = SET_VALUE_FLAG_Y Then
         strJournalDate = DateDMY2YMD(mskDate(CA_LOADED_DATE).Text)
         If Not LookUpAccJournal(strJournalDate) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   If Not UpdateRequestRefNo(OPT_LOADED, strJournalFlag) Then
      GoTo BEFORE_EXIT
   End If

   intCurrentRow = grdData.Row

   Call ClearGrid
   Call ClearDetail

   If Not ListRequest(False) Then
      GoTo BEFORE_EXIT
   End If

   grdData.Row = intCurrentRow

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveLoaded_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveTransferred_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim intCurrentRow As Integer
   Dim strJournalDate As String
   Dim strJournalFlag As String

   If Not ValidateDetail(OPT_TRANSFERRED) Then
      GoTo BEFORE_EXIT
   End If

   strJournalFlag = SET_VALUE_FLAG_N

   If chkTransferred.value = CHK_TRUE Then
      If JournalStepFlag(mCArray(grdData.Row, GCOL.C_LOADED_DATE) _
         , mCArray(grdData.Row, GCOL.C_TRANSFERRED_DATE) _
         , mCArray(grdData.Row, GCOL.C_JOURNAL_DATE)) = REF_NO_TYPE_TRANSFERRED Then
         strJournalFlag = SET_VALUE_FLAG_Y
      End If

      If strJournalFlag = SET_VALUE_FLAG_Y Then
         strJournalDate = DateDMY2YMD(mskDate(CA_TRANSFERRED_DATE).Text)
         If Not LookUpAccJournal(strJournalDate) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   If Not UpdateRequestRefNo(OPT_TRANSFERRED, strJournalFlag) Then
      GoTo BEFORE_EXIT
   End If
   
   intCurrentRow = grdData.Row
   
   Call ClearGrid
   Call ClearDetail
   
   If Not ListRequest(False) Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.Row = intCurrentRow
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveTransferred_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveTransferredAndCheque_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim intCurrentRow As Integer
   Dim frmCheque As frmACCS306
   Dim sReqId As String
   Dim sReqNo As String
   Dim sReqPerId As String
   Dim sPvType As String
   Dim strJournalDate As String
   Dim strJournalFlag As String

   If Not ValidateDetail(OPT_TRANSFERRED) Then
      GoTo BEFORE_EXIT
   End If

   strJournalFlag = SET_VALUE_FLAG_N

   If chkTransferred.value = CHK_TRUE Then
      If JournalStepFlag(mCArray(grdData.Row, GCOL.C_LOADED_DATE) _
      , mCArray(grdData.Row, GCOL.C_TRANSFERRED_DATE) _
      , mCArray(grdData.Row, GCOL.C_JOURNAL_DATE)) = REF_NO_TYPE_TRANSFERRED Then
         strJournalFlag = SET_VALUE_FLAG_Y
      End If

      If strJournalFlag = SET_VALUE_FLAG_Y Then
         strJournalDate = DateDMY2YMD(mskDate(CA_TRANSFERRED_DATE).Text)
         If Not LookUpAccJournal(strJournalDate) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   sReqId = mCArray(grdData.Row, GCOL.C_REQ_ID)
   sReqNo = mCArray(grdData.Row, GCOL.C_REQ_NO)
   sReqPerId = mCArray(grdData.Row, GCOL.C_REQ_PER_ID)
   sPvType = mCArray(grdData.Row, GCOL.C_PV_TYPE)
   
   If Not UpdateRequestRefNo(OPT_TRANSFERRED, strJournalFlag) Then
      GoTo BEFORE_EXIT
   End If
   
   intCurrentRow = grdData.Row
   
   Call ClearGrid
   Call ClearDetail
   
   If Not ListRequest(False) Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.Row = intCurrentRow
   
   Set frmCheque = New frmACCS306
   frmCheque.P_FLAG_ACCS303 = True
   frmCheque.P_ACCS303_REQ_ID = sReqId
   frmCheque.P_ACCS303_REQ_NO = sReqNo
   frmCheque.P_ACCS303_REQ_PER_ID = sReqPerId
   frmCheque.P_ACCS303_PV_TYPE = sPvType
   Load frmCheque
   
   Call Openform_Child(frmCheque)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveTransferredAndCheque_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode, txtOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub cboRefNoOption_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRefNoOption_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkLoaded_Click()
On Error GoTo ErrHandle
   
   If chkLoaded.value = CHK_TRUE Then
      Call FillDetail(OPT_LOADED, False)
      Call SetDetailSubMode(OPT_LOADED, False, True)
      Call ClearDetail(OPT_TRANSFERRED, True)
      If Len(mCArray(grdData.Row, GCOL.C_LOADED_DATE)) <> 0 Then
         Call SetDetailSubMode(OPT_TRANSFERRED, False, False)
      Else
         Call SetDetailSubMode(OPT_TRANSFERRED, True, False)
      End If
   Else
      Call ClearDetail(OPT_LOADED)
      Call SetDetailSubMode(OPT_LOADED, False, False)
      Call ClearDetail(OPT_TRANSFERRED)
      Call SetDetailSubMode(OPT_TRANSFERRED, True, False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkLoaded_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkTransferred_Click()
On Error GoTo ErrHandle
   
   If chkTransferred.value = CHK_TRUE Then
      Call FillDetail(OPT_LOADED)
      Call SetDetailSubMode(OPT_LOADED, True, True)
      Call FillDetail(OPT_TRANSFERRED, False)
      Call SetDetailSubMode(OPT_TRANSFERRED, False, True)
   Else
      Call FillDetail(OPT_LOADED)
      If Len(mCArray(grdData.Row, GCOL.C_TRANSFERRED_DATE)) <> 0 Then
         Call SetDetailSubMode(OPT_LOADED, True, True)
      Else
         Call SetDetailSubMode(OPT_LOADED, False, True)
      End If
      Call ClearDetail(OPT_TRANSFERRED)
      Call SetDetailSubMode(OPT_TRANSFERRED, False, False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkTransferred_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

  Call FillDetail

   If mCArray(grdData.Row, GCOL.C_JOURNAL_DATE) <> "" Then
      If (mskDate(CA_LOADED_DATE).Text <> gConstMskDate Or mskDate(CA_TRANSFERRED_DATE).Text <> gConstMskDate) Then
        cmdDetail.Visible = True
        cmdDetail.Enabled = True
      Else
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
      End If
   Else
      cmdDetail.Visible = False
      cmdDetail.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Select Case Index
      Case CA_REQ_DATE_FROM, CA_REQ_DATE_TO
         Call ClearGrid
         Call ClearDetail
      Case Else
         'Do Nothing
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   txtOrgName.Text = ""
   mskOrgCode.tag = ""
   
   Call ClearGrid
   Call ClearDetail
   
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

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim clsOrg As clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsOrg = New clsOrg
   If Not GetOrg_Acc(clsOrg, mskOrgCode) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = clsOrg.ORG_FULLCODE
   txtOrgName.Text = clsOrg.ORG_NAME
   mskOrgCode.tag = clsOrg.ORG_ID

BEFORE_EXIT:
   Set clsOrg = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReceiveBookNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtReceiveBookNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReceiveBookNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNoFrom_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNoFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNoTo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNoTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ฎีกา", 18, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เบิก", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการเบิก", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินขอเบิก", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ Load ไฟล์", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิง SAP R/3", 18, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่โอนเงิน", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชีเงินฝากธนาคาร", 18, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CHEQUE_AMT", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PV_TYPE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_TYPE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MONEY_RECEIVE_DATE", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtReqNoFrom.maxLength = 10
   txtReqNoTo.maxLength = 10
   txtSapR3No.maxLength = 10
   txtReceiveBookNo.maxLength = 20
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   mskOrgCode.tabIndex = Index
   Index = Index + 1
   cmdOrg.tabIndex = Index
   Index = Index + 1
   txtOrgName.tabIndex = Index
   Index = Index + 1
   txtReqNoFrom.tabIndex = Index
   Index = Index + 1
   txtReqNoTo.tabIndex = Index
   Index = Index + 1
   mskDate(CA_REQ_DATE_FROM).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_REQ_DATE_FROM).tabIndex = Index
   Index = Index + 1
   mskDate(CA_REQ_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_REQ_DATE_TO).tabIndex = Index
   Index = Index + 1
   cboRefNoOption.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   chkLoaded.tabIndex = Index
   Index = Index + 1
   txtSapR3No.tabIndex = Index
   Index = Index + 1
   mskDate(CA_LOADED_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_LOADED_DATE).tabIndex = Index
   Index = Index + 1
   cmdSaveLoaded.tabIndex = Index
   Index = Index + 1
   chkTransferred.tabIndex = Index
   Index = Index + 1
   mskDate(CA_TRANSFERRED_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_TRANSFERRED_DATE).tabIndex = Index
   Index = Index + 1
   txtReceiveBookNo.tabIndex = Index
   Index = Index + 1
   cmdSaveTransferred.tabIndex = Index
   Index = Index + 1
   cmdSaveTransferredAndCheque.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   cmdSearch.tag = "SEARCH"
   cmdSaveLoaded.tag = "SAVE_LOAD"
   cmdSaveTransferred.tag = "SAVE_TRANSFER"
   cmdSaveTransferredAndCheque.tag = "SAVE_TRANSFER"
   Call InitForm_Style(Me)
   
   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mskOrgCode.tag = gUser.ORG_ID
   
   mskOrgCode.Enabled = False
   cmdOrg.Enabled = False
   
   cboRefNoOption.Clear
   cboRefNoOption.AddItem "ยังไม่ได้บันทึกเลขที่อ้างอิงใดๆ"
   cboRefNoOption.AddItem "บันทึกเลขที่อ้างอิง SAP R/3 แล้ว"
   cboRefNoOption.AddItem "บันทึกเลขที่อ้างอิงการโอนแล้ว"
   cboRefNoOption.AddItem "ทั้งหมด"
   cboRefNoOption.listindex = 3
   
   Call SetDetailMode
   
   SendKeys "{TAB}"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
   If mskOrgCode.Enabled Then
      mskOrgCode.Text = gConstOrgFormat
      txtOrgName.Text = ""
      mskOrgCode.tag = ""
   End If
   
   txtReqNoFrom.Text = ""
   txtReqNoTo.Text = ""
   mskDate(CA_REQ_DATE_FROM).Text = gConstMskDate
   mskDate(CA_REQ_DATE_TO).Text = gConstMskDate
   
   cboRefNoOption.listindex = 3
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid(Optional ByVal sOption As String = 0)
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEX.Rebind
   Call SetDetailMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetail(Optional ByVal pOption As Integer = 0, Optional ByVal pClearChk As Boolean = False)
On Error GoTo ErrHandle

   Select Case pOption
      Case OPT_LOADED
         If pClearChk Then
            chkLoaded.value = CHK_FALSE
         End If
         mskDate(CA_LOADED_DATE).Text = gConstMskDate
         txtSapR3No.Text = ""
         
      Case OPT_TRANSFERRED
         If pClearChk Then
            chkTransferred.value = CHK_FALSE
         End If
         mskDate(CA_TRANSFERRED_DATE).Text = gConstMskDate
         
      Case Else
         chkLoaded.value = CHK_FALSE
         mskDate(CA_LOADED_DATE).Text = gConstMskDate
         txtSapR3No.Text = ""
         
         chkTransferred.value = CHK_FALSE
         mskDate(CA_TRANSFERRED_DATE).Text = gConstMskDate
         txtReceiveBookNo.Text = ""
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetail(Optional ByVal pOption As Integer = 0, Optional ByVal pFillChk As Boolean = True)
On Error GoTo ErrHandle
   
   If grdData.Row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Dim taxAmt As String
   Dim refTaxAmt As String
   
   taxAmt = mCArray(grdData.Row, GCOL.C_TOTAL_TAX_AMT)
   refTaxAmt = mCArray(grdData.Row, GCOL.C_REF_TOTAL_TAX_AMT)
   
   Select Case pOption
      Case OPT_LOADED
         If Len(mCArray(grdData.Row, GCOL.C_LOADED_DATE)) <> 0 Then
            If pFillChk Then
               chkLoaded.value = CHK_TRUE
            End If
            mskDate(CA_LOADED_DATE).Text = mCArray(grdData.Row, GCOL.C_LOADED_DATE)
            txtSapR3No.Text = mCArray(grdData.Row, GCOL.C_SAP_R3_NO)
         Else
            If pFillChk Then
               chkLoaded.value = CHK_FALSE
            End If
            mskDate(CA_LOADED_DATE).Text = gConstMskDate
            txtSapR3No.Text = ""
         End If
         
      Case OPT_TRANSFERRED
         If Len(mCArray(grdData.Row, GCOL.C_TRANSFERRED_DATE)) <> 0 Then
            If pFillChk Then
               chkTransferred.value = CHK_TRUE
            End If
            mskDate(CA_TRANSFERRED_DATE).Text = mCArray(grdData.Row, GCOL.C_TRANSFERRED_DATE)
            txtReceiveBookNo.Text = mCArray(grdData.Row, GCOL.C_RECEIVE_BOOK_NO)
         Else
            If pFillChk Then
               chkTransferred.value = CHK_FALSE
            End If
            mskDate(CA_TRANSFERRED_DATE).Text = gConstMskDate
            txtReceiveBookNo.Text = mCArray(grdData.Row, GCOL.C_RECEIVE_BOOK_NO)
         End If
         
      Case Else
         If Len(mCArray(grdData.Row, GCOL.C_LOADED_DATE)) <> 0 Then
            chkLoaded.value = CHK_TRUE
            mskDate(CA_LOADED_DATE).Text = mCArray(grdData.Row, GCOL.C_LOADED_DATE)
            txtSapR3No.Text = mCArray(grdData.Row, GCOL.C_SAP_R3_NO)
         Else
            chkLoaded.value = CHK_FALSE
            mskDate(CA_LOADED_DATE).Text = gConstMskDate
            txtSapR3No.Text = ""
         End If
         
         If Len(mCArray(grdData.Row, GCOL.C_TRANSFERRED_DATE)) <> 0 Then
            chkTransferred.value = CHK_TRUE
            mskDate(CA_TRANSFERRED_DATE).Text = mCArray(grdData.Row, GCOL.C_TRANSFERRED_DATE)
            txtReceiveBookNo.Text = mCArray(grdData.Row, GCOL.C_RECEIVE_BOOK_NO)
         Else
            chkTransferred.value = CHK_FALSE
            mskDate(CA_TRANSFERRED_DATE).Text = gConstMskDate
            txtReceiveBookNo.Text = mCArray(grdData.Row, GCOL.C_RECEIVE_BOOK_NO)
         End If
         
      If val(taxAmt) + val(refTaxAmt) <> 0 Then
         cmdPrint.Enabled = True
         cmdRelease.Enabled = True
      Else
         cmdPrint.Enabled = False
         cmdRelease.Enabled = False
      End If
      
         Call SetDetailMode
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Function EncodeRefNoOption(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 0
         EncodeRefNoOption = REF_NO_OPTION_1
      Case 1
         EncodeRefNoOption = REF_NO_OPTION_2
      Case 2
         EncodeRefNoOption = REF_NO_OPTION_3
      Case 3
         EncodeRefNoOption = REF_NO_OPTION_A
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeRefNoOption")
   Err.Raise gErrhandler.LastErrNo, "EncodeRefNoOption", gErrhandler.LastErrMsg
End Function

Private Sub SetDetailMode()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount <> 0 Then
      If mCArray(grdData.Row, GCOL.C_REQ_TYPE) = REQUEST_TYPE_1 Then
         If Len(mCArray(grdData.Row, GCOL.C_MONEY_RECEIVE_DATE)) <> 0 Then
            Call SetDetailSubMode(OPT_LOADED, True, True)
            Call SetDetailSubMode(OPT_TRANSFERRED, True, True)
         ElseIf Len(mCArray(grdData.Row, GCOL.C_TRANSFERRED_DATE)) <> 0 Then
            Call SetDetailSubMode(OPT_LOADED, True, True)
            Call SetDetailSubMode(OPT_TRANSFERRED, False, True)
         ElseIf Len(mCArray(grdData.Row, GCOL.C_LOADED_DATE)) <> 0 Then
            Call SetDetailSubMode(OPT_LOADED, False, True)
            Call SetDetailSubMode(OPT_TRANSFERRED, False, False)
         Else
            Call SetDetailSubMode(OPT_LOADED, False, False)
            Call SetDetailSubMode(OPT_TRANSFERRED, True, False)
         End If
         
      ElseIf mCArray(grdData.Row, GCOL.C_REQ_TYPE) = REQUEST_TYPE_2 Then
         If Len(mCArray(grdData.Row, GCOL.C_CHEQUE_AMT)) <> 0 Then
            If CDbl(mCArray(grdData.Row, GCOL.C_CHEQUE_AMT)) > 0 Then
               Call SetDetailSubMode(OPT_LOADED, True, True)
               Call SetDetailSubMode(OPT_TRANSFERRED, True, True)
            ElseIf Len(mCArray(grdData.Row, GCOL.C_TRANSFERRED_DATE)) <> 0 Then
               Call SetDetailSubMode(OPT_LOADED, True, True)
               Call SetDetailSubMode(OPT_TRANSFERRED, False, True)
            ElseIf Len(mCArray(grdData.Row, GCOL.C_LOADED_DATE)) <> 0 Then
               Call SetDetailSubMode(OPT_LOADED, False, True)
               Call SetDetailSubMode(OPT_TRANSFERRED, False, False)
            Else
               Call SetDetailSubMode(OPT_LOADED, False, False)
               Call SetDetailSubMode(OPT_TRANSFERRED, True, False)
            End If
         ElseIf Len(mCArray(grdData.Row, GCOL.C_TRANSFERRED_DATE)) <> 0 Then
            Call SetDetailSubMode(OPT_LOADED, True, True)
            Call SetDetailSubMode(OPT_TRANSFERRED, False, True)
         ElseIf Len(mCArray(grdData.Row, GCOL.C_LOADED_DATE)) <> 0 Then
            Call SetDetailSubMode(OPT_LOADED, False, True)
            Call SetDetailSubMode(OPT_TRANSFERRED, False, False)
         Else
            Call SetDetailSubMode(OPT_LOADED, False, False)
            Call SetDetailSubMode(OPT_TRANSFERRED, True, False)
         End If
         
      End If
      
   Else
      Call SetDetailSubMode(OPT_LOADED, True, False)
      Call SetDetailSubMode(OPT_TRANSFERRED, True, False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailSubMode(ByVal pOption As Integer, ByVal pFrameLocked As Boolean, ByVal pChkEnabled As Boolean)
On Error GoTo ErrHandle
   
   Select Case pOption
      Case OPT_LOADED
         If pChkEnabled Then
            chkLoaded.Enabled = Not pFrameLocked
            lblDate(CA_LOADED_DATE).ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            mskDate(CA_LOADED_DATE).Enabled = Not pFrameLocked
            cmdDate(CA_LOADED_DATE).Enabled = Not pFrameLocked
            lblSapR3No.ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            txtSapR3No.Enabled = Not pFrameLocked
            cmdSaveLoaded.Enabled = Not pFrameLocked And cBoolTag(cmdSaveLoaded.tag)
         Else
            chkLoaded.Enabled = Not pFrameLocked
            lblDate(CA_LOADED_DATE).ForeColor = CONST_TEXT_BLACK
            mskDate(CA_LOADED_DATE).Enabled = False
            cmdDate(CA_LOADED_DATE).Enabled = False
            lblSapR3No.ForeColor = CONST_TEXT_BLACK
            txtSapR3No.Enabled = False
            If Len(mCArray(grdData.Row, GCOL.C_LOADED_DATE)) <> 0 Then
               cmdSaveLoaded.Enabled = Not pFrameLocked And cBoolTag(cmdSaveLoaded.tag)
            Else
               cmdSaveLoaded.Enabled = False
            End If
         End If
         
      Case OPT_TRANSFERRED
         If pChkEnabled Then
            chkTransferred.Enabled = Not pFrameLocked
            lblDate(CA_TRANSFERRED_DATE).ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            mskDate(CA_TRANSFERRED_DATE).Enabled = Not pFrameLocked
            cmdDate(CA_TRANSFERRED_DATE).Enabled = Not pFrameLocked
            lblReceiveBookNo.ForeColor = CONST_TEXT_BLACK
            txtReceiveBookNo.Enabled = False
            cmdSaveTransferred.Enabled = Not pFrameLocked And cBoolTag(cmdSaveTransferred.tag)
            If mCArray(grdData.Row, GCOL.C_REQ_TYPE) = REQUEST_TYPE_2 Then
               cmdSaveTransferredAndCheque.Enabled = Not pFrameLocked _
                                                      And cBoolTag(cmdSaveTransferredAndCheque.tag) _
                                                      And (mCArray(grdData.Row, GCOL.C_PV_ESTIMATE_FLAG) <> "Y")
            Else
               cmdSaveTransferredAndCheque.Enabled = False
            End If
         Else
            chkTransferred.Enabled = Not pFrameLocked
            lblDate(CA_TRANSFERRED_DATE).ForeColor = CONST_TEXT_BLACK
            mskDate(CA_TRANSFERRED_DATE).Enabled = False
            cmdDate(CA_TRANSFERRED_DATE).Enabled = False
            lblReceiveBookNo.ForeColor = CONST_TEXT_BLACK
            txtReceiveBookNo.Enabled = False
            If Len(mCArray(grdData.Row, GCOL.C_TRANSFERRED_DATE)) <> 0 Then
               cmdSaveTransferred.Enabled = Not pFrameLocked And cBoolTag(cmdSaveTransferred.tag)
               cmdSaveTransferredAndCheque.Enabled = False
            Else
               cmdSaveTransferred.Enabled = False
               cmdSaveTransferredAndCheque.Enabled = False
            End If
         End If
         
   End Select
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailSubMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailSubMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   If mskOrgCode.Text = gConstOrgFormat _
   And Len(txtReqNoFrom.Text) = 0 _
   And Len(txtReqNoTo.Text) = 0 _
   And mskDate(CA_REQ_DATE_FROM).Text = gConstMskDate _
   And mskDate(CA_REQ_DATE_TO).Text = gConstMskDate Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtReqNoFrom, txtReqNoTo, "เลขที่ฎีกา (จาก)", "เลขที่ฎีกา (ถึง)", False, False, TextBoxStyle_String, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtReqNoFrom.Enabled And txtReqNoTo.Visible Then
               txtReqNoFrom.SetFocus
            End If
         Case ERR_TYPE_TO
            If txtReqNoTo.Enabled And txtReqNoTo.Visible Then
               txtReqNoTo.SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_REQ_DATE_FROM), mskDate(CA_REQ_DATE_TO), "วันที่ขอเบิก (จาก)", "วันที่ขอเบิก (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_REQ_DATE_FROM).Enabled Then
               mskDate(CA_REQ_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_REQ_DATE_TO).Enabled Then
               mskDate(CA_REQ_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail(ByVal sOption As String) As Boolean
On Error GoTo ErrHandle
   
   ValidateDetail = False
   
   Select Case sOption
      Case OPT_LOADED
         If chkLoaded.value = CHK_TRUE Then
            If Not AccValidate_Number(txtSapR3No.Text, lblSapR3No.Caption, True) Then
               mLock.UnlockUI
               If txtSapR3No.Enabled Then
                  txtSapR3No.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Lengh(txtSapR3No.Text, lblSapR3No.Caption, 10, txtSapR3No.maxLength, True) Then
               mLock.UnlockUI
               If txtSapR3No.Enabled Then
                  txtSapR3No.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Date(mskDate(CA_LOADED_DATE).Text, "วันที่บันทึกข้อมูลในระบบ GFMIS", True, True) Then
               mLock.UnlockUI
               If mskDate(CA_LOADED_DATE).Enabled Then
                  mskDate(CA_LOADED_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Date_Compare(mskDate(CA_LOADED_DATE).Text, mCArray(grdData.Row, GCOL.C_REQ_DATE), "วันที่บันทึกข้อมูลในระบบ GFMIS", "วันที่ขอเบิก", DATECMP_LESSER) Then
               mLock.UnlockUI
               If mskDate(CA_LOADED_DATE).Enabled Then
                  mskDate(CA_LOADED_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
         End If
         
      Case OPT_TRANSFERRED
         If chkTransferred.value = CHK_TRUE Then
            If Not AccValidate_Date(mskDate(CA_TRANSFERRED_DATE).Text, "วันที่ได้รับเงินจากคลัง", True, True) Then
               mLock.UnlockUI
               If mskDate(CA_TRANSFERRED_DATE).Enabled Then
                  mskDate(CA_TRANSFERRED_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Date_Compare(mskDate(CA_TRANSFERRED_DATE).Text, mCArray(grdData.Row, GCOL.C_LOADED_DATE), "วันที่ได้รับเงินจากคลัง", "วันที่บันทึกข้อมูลในระบบ GFMIS", DATECMP_LESSER) Then
               mLock.UnlockUI
               If mskDate(CA_LOADED_DATE).Enabled Then
                  mskDate(CA_LOADED_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
   End Select
   
   ValidateDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Function ListRequest(Optional ByVal pShowDataNotFound As Boolean = True) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   Dim strTmp As String
   
   Dim strOrgID As String
   Dim strReqNoFrom As String
   Dim strReqNoTo As String
   Dim strReqDateFrom As String
   Dim strReqDateTo As String
   Dim strReqType As String
   Dim strStatus As String
   Dim strRefNoOption As String
   
   ListRequest = False
   
   strServiceName = "A3_LstRequest"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = mskOrgCode.tag
   strReqNoFrom = txtReqNoFrom.Text
   strReqNoTo = txtReqNoTo.Text
   strReqDateFrom = DateDMY2YMD(mskDate(CA_REQ_DATE_FROM).Text)
   strReqDateTo = DateDMY2YMD(mskDate(CA_REQ_DATE_TO).Text)
   strReqType = REQUEST_TYPE_ALL
   strStatus = REQUEST_STATUS_Y
   strRefNoOption = EncodeRefNoOption(cboRefNoOption.listindex)
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_REQ_NO", strReqNoFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_REQ_NO", strReqNoTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_DATE", strReqDateFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_DATE", strReqDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_TYPE", strReqType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", strStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REF_NO_OPTION", strRefNoOption) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, pShowDataNotFound) Then GoTo BEFORE_EXIT

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))

   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData

   With cls
      If Not .Init(gSaSc, columnpipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_REQ_ID, "REQ_ID")
      Call .SetValue(GCOL.C_REQ_NO, "REQ_NO")
      Call .SetValue(GCOL.C_REQ_NAME, "REQ_NAME")
      Call .SetValue(GCOL.C_REQ_DATE, "REQ_DATE")
      Call .SetValue(GCOL.C_TOTAL_DOC_AMT, "TOTAL_DOC_AMT")
      Call .SetValue(GCOL.C_TOTAL_REQ_AMT, "TOTAL_REQ_AMT")
      Call .SetValue(GCOL.C_LOADED_DATE, "LOADED_DATE")
      Call .SetValue(GCOL.C_SAP_R3_NO, "SAP_R3_NO")
      Call .SetValue(GCOL.C_TRANSFERRED_DATE, "TRANSFERRED_DATE")
      Call .SetValue(GCOL.C_RECEIVE_BOOK_NO, "RECEIVE_BOOK_NO")
      Call .SetValue(GCOL.C_CHEQUE_AMT, "CHEQUE_AMT")
      Call .SetValue(GCOL.C_PV_TYPE, "PV_TYPE")
      Call .SetValue(GCOL.C_REQ_TYPE, "REQ_TYPE")
      Call .SetValue(GCOL.C_MONEY_RECEIVE_DATE, "MONEY_RECEIVE_DATE")
      Call .SetValue(GCOL.C_REQ_PER_ID, "REQ_PER_ID")
      Call .SetValue(GCOL.C_PV_ESTIMATE_FLAG, "PV_ESTIMATE_FLAG")
      Call .SetValue(GCOL.C_TOTAL_TAX_AMT, "TOTAL_TAX_AMT")
      Call .SetValue(GCOL.C_REF_TOTAL_TAX_AMT, "REF_TOTAL_TAX_AMT")
      Call .SetValue(GCOL.C_JOURNAL_DATE, "JOURNAL_DATE")

      For i = 1 To lngRowCount
         strData(GCOL.C_REQ_ID) = .GetValue(GCOL.C_REQ_ID)
         strData(GCOL.C_REQ_NO) = .GetValue(GCOL.C_REQ_NO)
         strData(GCOL.C_REQ_NAME) = .GetValue(GCOL.C_REQ_NAME)
         strData(GCOL.C_REQ_DATE) = ThaiDate(.GetValue(GCOL.C_REQ_DATE))
         strData(GCOL.C_TOTAL_DOC_AMT) = Format_Number(.GetValue(GCOL.C_TOTAL_DOC_AMT))
         strData(GCOL.C_TOTAL_REQ_AMT) = Format_Number(.GetValue(GCOL.C_TOTAL_REQ_AMT))
         strData(GCOL.C_LOADED_DATE) = ThaiDate(.GetValue(GCOL.C_LOADED_DATE))
         strData(GCOL.C_SAP_R3_NO) = .GetValue(GCOL.C_SAP_R3_NO)
         strData(GCOL.C_TRANSFERRED_DATE) = ThaiDate(.GetValue(GCOL.C_TRANSFERRED_DATE))
         strData(GCOL.C_RECEIVE_BOOK_NO) = Format_BookBankNo(.GetValue(GCOL.C_RECEIVE_BOOK_NO))
         strTmp = .GetValue(GCOL.C_CHEQUE_AMT)
         strData(GCOL.C_CHEQUE_AMT) = IIf(Len(strTmp) = 0, "", Format_Number(strTmp))
         strData(GCOL.C_PV_TYPE) = .GetValue(GCOL.C_PV_TYPE)
         strData(GCOL.C_REQ_TYPE) = .GetValue(GCOL.C_REQ_TYPE)
         strData(GCOL.C_REQ_TYPE_DESC) = DecodeReqType(strData(GCOL.C_REQ_TYPE))
         strData(GCOL.C_MONEY_RECEIVE_DATE) = ThaiDate(.GetValue(GCOL.C_MONEY_RECEIVE_DATE))
         strData(GCOL.C_REQ_PER_ID) = .GetValue(GCOL.C_REQ_PER_ID)
         strData(GCOL.C_PV_ESTIMATE_FLAG) = .GetValue(GCOL.C_PV_ESTIMATE_FLAG)
         strData(GCOL.C_TOTAL_TAX_AMT) = .GetValue(GCOL.C_TOTAL_TAX_AMT)
         strData(GCOL.C_REF_TOTAL_TAX_AMT) = .GetValue(GCOL.C_REF_TOTAL_TAX_AMT)
         strData(GCOL.C_JOURNAL_DATE) = ThaiDate(.GetValue(GCOL.C_JOURNAL_DATE))

         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   ListRequest = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListRequest")
   Err.Raise gErrhandler.LastErrNo, "ListRequest", gErrhandler.LastErrMsg
End Function

Private Function UpdateRequestRefNo(ByVal sOption As String, pJournalFlag As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strReqID As String
   Dim strRefNoType As String
   Dim strSetValueFlag As String
   Dim strLoadedDate As String
   Dim strSAPR3No As String
   Dim strTransferredDate As String
   Dim strUserFirstName As String
   Dim strUserLastName As String
   Dim strUserFullname As String
   Dim strBudgetYear As String

   UpdateRequestRefNo = False
   
   strServiceName = "A3_UpdRequestRefNo"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strReqID = mCArray(grdData.Row, GCOL.C_REQ_ID)

   Select Case sOption
      Case OPT_LOADED
         strRefNoType = REF_NO_TYPE_LOADED
         strSetValueFlag = IIf(chkLoaded.value = CHK_TRUE, SET_VALUE_FLAG_Y, SET_VALUE_FLAG_N)
         strLoadedDate = DateDMY2YMD(mskDate(CA_LOADED_DATE).Text)
         strSAPR3No = Trim$(txtSapR3No.Text)

         If strSetValueFlag = SET_VALUE_FLAG_Y Then
            strUserFullname = ""

            If pJournalFlag = SET_VALUE_FLAG_Y Then
               strBudgetYear = mCArrayJournal(1, GCOL_JR.C_JR_BUDGET_YEAR)

               If Not mClsJournal.AddVar_InsAcc(lngSin) Then
                  GoTo BEFORE_EXIT
               End If
            End If
         End If

      Case OPT_TRANSFERRED
         strRefNoType = REF_NO_TYPE_TRANSFERRED
         strSetValueFlag = IIf(chkTransferred.value = CHK_TRUE, SET_VALUE_FLAG_Y, SET_VALUE_FLAG_N)
         strTransferredDate = DateDMY2YMD(mskDate(CA_TRANSFERRED_DATE).Text)
         
         If strSetValueFlag = SET_VALUE_FLAG_Y Then
            strUserFullname = ""
            strLoadedDate = DateDMY2YMD(mskDate(CA_LOADED_DATE).Text)

            If pJournalFlag = SET_VALUE_FLAG_Y Then
               strBudgetYear = mCArrayJournal(1, GCOL_JR.C_JR_BUDGET_YEAR)

               If Not mClsJournal.AddVar_InsAcc(lngSin) Then
                  GoTo BEFORE_EXIT
               End If
            End If
         End If
   End Select
   
   strUserFirstName = gUser.FirstName
   strUserLastName = gUser.LastName
   
   If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", strReqID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REF_NO_TYPE", strRefNoType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SET_VALUE_FLAG", strSetValueFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "LOADED_DATE", strLoadedDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SAP_R3_NO", strSAPR3No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFERRED_DATE", strTransferredDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_FIRST_NAME", strUserFirstName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_LAST_NAME", strUserLastName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_FULL_NAME", strUserFullname) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JOURNAL_FLAG", pJournalFlag) Then GoTo BEFORE_EXIT
    
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   
   UpdateRequestRefNo = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateRequestRefNo")
   Err.Raise gErrhandler.LastErrNo, "UpdateRequestRefNo", gErrhandler.LastErrMsg
End Function

Private Function ListRequestForJournal(pJournalDate As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strReqID As String
   Dim strJournalDate As String
   
   ListRequestForJournal = False
   
   strServiceName = "A3_LstRequestForJournal"
   
   Set mCArrayJournal = New CgrdArray
   mCArrayJournal.Init (GCOL_JR.C_JR_COUNT)
   mCArrayJournal.Clear

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strReqID = mCArray(grdData.Row, GCOL.C_REQ_ID)

   strJournalDate = pJournalDate
'   strJournalDate = DateDMY2YMD(mskDate(CA_TRANSFERRED_DATE).Text)
'   strJournalDate = DateDMY2YMD(mskDate(CA_LOADED_DATE).Text)

   If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", strReqID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JOURNAL_DATE", strJournalDate) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL_JR.C_JR_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSaSc, columnpipe, lngRowCount, GCOL_JR.C_JR_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL_JR.C_JR_JOURNAL_DESC, "JOURNAL_DESC")
      Call .SetValue(GCOL_JR.C_JR_EF_TYPE, "EF_TYPE")
      Call .SetValue(GCOL_JR.C_JR_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL_JR.C_JR_ACC_ID, "ACC_ID")
      Call .SetValue(GCOL_JR.C_JR_JR_FLAG, "JR_FLAG")
      Call .SetValue(GCOL_JR.C_JR_JR_AMT, "JR_AMT")
      
      For i = 1 To lngRowCount
         strData(GCOL_JR.C_JR_JOURNAL_DESC) = .GetValue(GCOL_JR.C_JR_JOURNAL_DESC)
         strData(GCOL_JR.C_JR_EF_TYPE) = .GetValue(GCOL_JR.C_JR_EF_TYPE)
         strData(GCOL_JR.C_JR_BUDGET_YEAR) = .GetValue(GCOL_JR.C_JR_BUDGET_YEAR)
         strData(GCOL_JR.C_JR_ACC_ID) = .GetValue(GCOL_JR.C_JR_ACC_ID)
         strData(GCOL_JR.C_JR_JR_FLAG) = .GetValue(GCOL_JR.C_JR_JR_FLAG)
         strData(GCOL_JR.C_JR_JR_AMT) = .GetValue(GCOL_JR.C_JR_JR_AMT)
         
         If Not mCArrayJournal.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   ListRequestForJournal = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListRequestForJournal")
   Err.Raise gErrhandler.LastErrNo, "ListRequestForJournal", gErrhandler.LastErrMsg
End Function

Private Function LookUpAccJournal(pJournalDate As String) As Boolean
On Error GoTo ErrHandle
   
   LookUpAccJournal = False
   
   Dim i As Integer
   Dim strBudgetYear As String
   Dim strOrgID As String
   Dim strJournalDate As String
   Dim strJournalDesc As String
   Dim strEfType As String
   Dim strJrFlag As String
   Dim strJrAmt As String
   Dim strAccID As String
   Dim strTmpJournalDesc As String
   
   If Not ListRequestForJournal(pJournalDate) Then
      GoTo BEFORE_EXIT
   End If
   
   Set mClsJournal = New clsAccJournal
   Call mClsJournal.Initialize
   
   For i = 1 To mCArrayJournal.ItemCount
      strBudgetYear = mCArrayJournal(i, GCOL_JR.C_JR_BUDGET_YEAR)
      strOrgID = mskOrgCode.tag
      strJournalDate = pJournalDate
'      strJournalDate = DateDMY2YMD(mskDate(CA_LOADED_DATE).Text)
'      strJournalDate = DateDMY2YMD(mskDate(CA_TRANSFERRED_DATE).Text)
      strJournalDesc = mCArrayJournal(i, GCOL_JR.C_JR_JOURNAL_DESC)
      strEfType = mCArrayJournal(i, GCOL_JR.C_JR_EF_TYPE)
      strJrFlag = mCArrayJournal(i, GCOL_JR.C_JR_JR_FLAG)
      strJrAmt = mCArrayJournal(i, GCOL_JR.C_JR_JR_AMT)
      strAccID = mCArrayJournal(i, GCOL_JR.C_JR_ACC_ID)
      
      If strJournalDesc <> strTmpJournalDesc Then
         Call mClsJournal.AddHeader(strBudgetYear, strOrgID, strJournalDate, strJournalDesc, strEfType)
      End If
      
      Call mClsJournal.AddJrDetail(strJrFlag, strJrAmt, strAccID, "", "", "")
      strTmpJournalDesc = strJournalDesc
   Next i
   
   If Not mClsJournal.ShowLookUpAccJR Then
      GoTo BEFORE_EXIT
   End If
   
   LookUpAccJournal = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Function DecodeReqType(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case REQUEST_TYPE_1
         DecodeReqType = REQUEST_TYPE_1_DESC
      Case REQUEST_TYPE_2
         DecodeReqType = REQUEST_TYPE_2_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeReqType")
   Err.Raise gErrhandler.LastErrNo, "DecodeReqType", gErrhandler.LastErrMsg
End Function

Public Sub RefreshData()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim intCurrentRow As Integer
   
   intCurrentRow = grdData.Row
   
   Call ClearGrid
   Call ClearDetail
   
   If Not ListRequest Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.Row = intCurrentRow
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "RefreshData")
   Err.Raise gErrhandler.LastErrNo, "RefreshData", gErrhandler.LastErrMsg
End Sub

Private Function JournalStepFlag(pLoadedDate As String, pTransferredDate As String, pJournalDate As String) As String
On Error GoTo ErrHandle
   JournalStepFlag = ""

   If (pJournalDate = "") Then
      JournalStepFlag = REF_NO_TYPE_LOADED
   Else
      If (DateCompare(pJournalDate, pLoadedDate) = 0) _
      Or ((DateCompare(pJournalDate, pLoadedDate) = 0) _
      And (DateCompare(pLoadedDate, pTransferredDate) = 0)) Then

         JournalStepFlag = REF_NO_TYPE_LOADED
      ElseIf (DateCompare(pJournalDate, pTransferredDate) = 0) _
      And (DateCompare(pLoadedDate, pTransferredDate) <> 0) Then

         JournalStepFlag = REF_NO_TYPE_TRANSFERRED
      End If
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "JournalStepFlag")
   Err.Raise gErrhandler.LastErrNo, "JournalStepFlag", gErrhandler.LastErrMsg
End Function
