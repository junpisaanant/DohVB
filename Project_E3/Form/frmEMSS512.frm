VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS512 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS512.frx":0000
   ClientHeight    =   7380
   ClientLeft      =   1920
   ClientTop       =   2535
   ClientWidth     =   11805
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7380
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdShowDocInProgress 
      Caption         =   "รายการเอกสารที่ยังไม่ปิดงาน"
      Height          =   375
      Left            =   6090
      TabIndex        =   37
      Top             =   6720
      Width           =   2200
   End
   Begin VB.CommandButton cmdCancelRequest 
      Caption         =   "Dummy4"
      Height          =   375
      Left            =   9300
      TabIndex        =   35
      Top             =   6960
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdConfirmRequest 
      Caption         =   "Dummy3"
      Height          =   375
      Left            =   8490
      TabIndex        =   34
      Top             =   6960
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdRequestCancel 
      Caption         =   "Dummy2"
      Height          =   375
      Left            =   7680
      TabIndex        =   33
      Top             =   6960
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdConfirmExpSum 
      Caption         =   "Dummy1"
      Height          =   375
      Left            =   6870
      TabIndex        =   32
      Top             =   6960
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10410
      TabIndex        =   30
      Top             =   6720
      Width           =   1200
   End
   Begin VB.CommandButton cmdCal 
      Caption         =   "ประมวลผล"
      Height          =   375
      Left            =   30
      TabIndex        =   29
      Top             =   6720
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4800
      TabIndex        =   27
      Top             =   6720
      Width           =   1200
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบข้อมูล"
      Height          =   375
      Left            =   3540
      TabIndex        =   26
      Top             =   6720
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6795
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11655
      Begin VB.Frame fraUser 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   315
         Left            =   180
         TabIndex        =   16
         Top             =   6360
         Width           =   11295
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   720
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   15
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtCreateDatetime 
            Height          =   315
            Left            =   3540
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   15
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   15
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtUpdateDatetime 
            Height          =   315
            Left            =   9300
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   15
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   180
            TabIndex        =   24
            Top             =   60
            Width           =   555
         End
         Begin VB.Label lblCreateDatetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2880
            TabIndex        =   23
            Top             =   60
            Width           =   855
         End
         Begin VB.Label lblUpdateDatetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   22
            Top             =   60
            Width           =   915
         End
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   21
            Top             =   60
            Width           =   735
         End
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00E8EFE0&
         Height          =   2325
         Left            =   150
         TabIndex        =   1
         Top             =   150
         Width           =   11355
         Begin VB.ComboBox cboMonth 
            Height          =   315
            ItemData        =   "frmEMSS512.frx":0005
            Left            =   2340
            List            =   "frmEMSS512.frx":0007
            Style           =   2  'Dropdown List
            TabIndex        =   5
            Top             =   570
            Width           =   1575
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Left            =   3120
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   210
            Width           =   365
         End
         Begin VB.CommandButton cmdShow 
            Caption         =   "แสดงข้อมูล"
            Height          =   375
            Left            =   9030
            TabIndex        =   3
            Top             =   210
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtComputeUser 
            Height          =   315
            Left            =   2340
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   930
            Width           =   2200
            _ExtentX        =   3889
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3495
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   210
            Width           =   4500
            _ExtentX        =   7938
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   5460
            TabIndex        =   7
            Top             =   570
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   2643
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Left            =   2340
            TabIndex        =   8
            Top             =   210
            Width           =   760
            _ExtentX        =   1349
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtComputeDate 
            Height          =   315
            Left            =   5455
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   930
            Width           =   2540
            _ExtentX        =   4471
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
         Begin VB.Label lblReqCancel 
            Alignment       =   2  'Center
            BackColor       =   &H00E8EFE0&
            Caption         =   "กรุณาติดต่อส่วนกลาง (สำนักเครื่องกลและสื่อสาร) เพื่อให้ทำการอนุมัติการขอยกเลิกการสรุปข้อมูล"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   315
            Left            =   60
            TabIndex        =   36
            Top             =   1890
            Width           =   11235
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "เดือนที่คำนวณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1240
            TabIndex        =   15
            Top             =   630
            Width           =   1020
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1000
            TabIndex        =   14
            Top             =   270
            Width           =   1260
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "พ.ศ."
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5055
            TabIndex        =   13
            Top             =   630
            Width           =   330
         End
         Begin VB.Label lblComputeStatus 
            Alignment       =   2  'Center
            BackColor       =   &H00E8EFE0&
            Caption         =   "สถานะ - ยกเลิกการสรุปข้อมูล"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   18
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   525
            Left            =   420
            TabIndex        =   12
            Top             =   1380
            Width           =   10485
         End
         Begin VB.Label lblComputeUser 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้จัดทำ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1780
            TabIndex        =   11
            Top             =   990
            Width           =   480
         End
         Begin VB.Label lblComputeDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่จัดทำ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4695
            TabIndex        =   10
            Top             =   990
            Width           =   690
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3795
         Left            =   150
         TabIndex        =   25
         Top             =   2520
         Width           =   11355
         _ExtentX        =   20029
         _ExtentY        =   6694
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS512.frx":0009
         FormatStyle(2)  =   "frmEMSS512.frx":0165
         FormatStyle(3)  =   "frmEMSS512.frx":0215
         FormatStyle(4)  =   "frmEMSS512.frx":02C9
         FormatStyle(5)  =   "frmEMSS512.frx":03A1
         FormatStyle(6)  =   "frmEMSS512.frx":0459
         FormatStyle(7)  =   "frmEMSS512.frx":0539
         ImageCount      =   0
         PrinterProperties=   "frmEMSS512.frx":0559
      End
   End
   Begin VB.CommandButton cmdCancelCal 
      Caption         =   "ขอยกเลิกการสรุปข้อมูล"
      Height          =   375
      Left            =   1260
      TabIndex        =   28
      Top             =   6720
      Visible         =   0   'False
      Width           =   2200
   End
   Begin VB.CommandButton cmdCalTmp 
      Caption         =   "ยืนยันยกเลิก"
      Height          =   375
      Left            =   1260
      TabIndex        =   31
      Top             =   6720
      Visible         =   0   'False
      Width           =   1200
   End
End
Attribute VB_Name = "frmEMSS512"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI

Private Const MODULE_NAME = "frmEMSS512"
Private Const FORM_TITLE = "สรุปค่าใช้จ่ายการซ่อมประจำเดือน"
Private Const SCREEN_ID = "EMSS512"

Private Const CONST_COL_COUNT = 12

Private Const CONST_SEQUENCE = 0
Private Const CONST_COMPUTE_DATE = 1
Private Const CONST_COMPUTE_STATUS_DESC = 2
Private Const CONST_CREATE_USER = 3
Private Const CONST_CREATE_ORG_FULL_NAME = 4
Private Const CONST_CREATE_ORG_CODE = 5
Private Const CONST_CREATE_ORG_NAME = 6
Private Const CONST_CREATE_ORG_SUBCODE = 7
Private Const CONST_COMPUTE_STATUS = 8
Private Const CONST_CREATE_DATETIME = 9
Private Const CONST_UPDATE_USER = 10
Private Const CONST_UPDATE_DATETIME = 11

Private Const CONST_BUTTON_GAP = 60
Private Const CONST_BUTTON_LEFT_INIT = 30

Private Const CONST_SERVICE_OPTION_CONFIRM_EXP_SUM = "1"
Private Const CONST_SERVICE_OPTION_REQUEST_CANCEL = "2"
Private Const CONST_SERVICE_OPTION_CONFIRM_REQUEST = "3"
Private Const CONST_SERVICE_OPTION_CANCEL_REQUEST = "4"

Private Enum BEFSUM
   C_SEQ
   C_APP_TYPE
   C_DOC_DATE
   C_DOC_NO
   C_DOH_NO
   C_DOC_TYPE
   C_COUNT
End Enum

Private mCGridEx As CGridEX
Private mCArray As CGrdArray
Private mCArrBefSum As CGrdArray

Private mStatus As String
Private mSumID As String
Private mOrgID As String
Private mOrgCode As String
Private mMonth As String
Private mBDYear As String

Private mIsExecuting As Boolean
Private mDocInProgress As Boolean
Private mWarning As Boolean
Private mDefaultInput As Boolean
Private bFromMenu As Boolean

'###############################################
'##                                              Property                                                    ##
'###############################################
Public Property Let SetIsWarning(pData As Boolean)
   mWarning = pData
End Property

Public Property Let SetSumID(pData As String)
   mSumID = pData
End Property

Public Property Let SetInput(pOrgID As String, pOrgCode As String, pMonth As String, pBDYear As String)
   mDefaultInput = True
   mOrgID = pOrgID
   mOrgCode = pOrgCode
   mMonth = pMonth
   mBDYear = pBDYear
End Property

Public Property Let SetFromMenu(pData As Boolean)
   bFromMenu = pData
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = FORM_TITLE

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
    Call mLock.init(Me)
    
    Me.tag = SCREEN_ID & "-" & gCurrBudgetType
    cmdShow.tag = "SEARCH"
    cmdCal.tag = "EXP_SUM"
    cmdConfirmExpSum.tag = "CONFIRM_EXP_SUM"
    cmdRequestCancel.tag = "REQUEST_CANCEL"
    cmdConfirmRequest.tag = "CONFIRM_REQUEST"
    cmdCancelRequest.tag = "CANCEL_REQUEST"
    cmdDelete.tag = "DELETE"
    cmdSearch.tag = "SEARCH"
    cmdOrg.tag = "SEARCH"
    Call InitForm_Style(Me)

   Call initGrid
   Call SetInitControlProperty
   Call SetTabIndex
   Call InitData
   lblReqCancel.Visible = False
   
   fraCondition.Enabled = cBoolTag(cmdSearch.tag)
   
   If mWarning And Not mDefaultInput Then
      If Not GetExpSum Then
          Call SetLocalMode
          GoTo BEFORE_EXIT
      End If
   End If
   
   If mWarning And mDefaultInput Then
      'Call SetDefaultInput
      mskOrgCode.Text = Format_Org(mOrgCode)
      mskOrgCode.tag = mOrgID
      Call mskOrgCode_KeyPress(vbKeyReturn)
      cboMonth.listindex = Val(mMonth) - 1
      txtYear.Text = mBDYear
      If Not GetExpSum Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   Call SetLocalMode
'   mskOrgCode.Text = Format_Org(mOrgCode)
'   mskOrgCode.tag = mOrgID
'   cboMonth.listindex = Val(mMonth) - 1
'   txtYear.Text = mBDYear
'
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS815
   
   Set frm = New frmEMSS815
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      mskOrgCode.Text = Format_Org(frm.gOrg_Code & frm.gORG_SUBCODE)
      mskOrgCode.tag = frm.gOrg_ID
      txtOrgName.Text = frm.gOrg_Name
   End If
   
BEFORE_EXIT:
   Set frm = Nothing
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

Private Sub cmdShow_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mIsExecuting = True
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   mSumID = ""
   
   If Not GetExpSum Then
      GoTo BEFORE_EXIT
   End If
     
   Call SetLocalMode
   
BEFORE_EXIT:
   mIsExecuting = False
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   mIsExecuting = False
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdShow_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCal_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim isEOF As Boolean
   isEOF = False
   mSumID = ""
   If Not ListBeforeSummary(isEOF) Then GoTo BEFORE_EXIT
   
   If isEOF Then
      If Not InsertSumExp Then GoTo BEFORE_EXIT
      If Not GetExpSum Then GoTo BEFORE_EXIT
   Else
      MsgBox "ไม่สามารถสรุปค่าใช้จ่ายในการซ่อมประจำเดือน " & cboMonth.Text & " พ.ศ. " & txtYear.Text & " ได้ เนื่องจากมีเอกสารที่ยังไม่ได้ปิดงาน", vbExclamation, MSG_TITLE_INFORMATION
      mDocInProgress = True
   End If
   
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelCal_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim serviceOption As String
   
   Select Case mStatus
      Case COMPUTE_STATUS_O
         serviceOption = CONST_SERVICE_OPTION_CONFIRM_EXP_SUM
      Case COMPUTE_STATUS_C
         serviceOption = CONST_SERVICE_OPTION_REQUEST_CANCEL
      Case COMPUTE_STATUS_R
         If gUser.Org_Center = "Y" Then
            If gUser.ORG_ID = mskOrgCode.tag Then
               serviceOption = CONST_SERVICE_OPTION_CANCEL_REQUEST
            Else
               serviceOption = CONST_SERVICE_OPTION_CONFIRM_REQUEST
            End If
         Else
            serviceOption = CONST_SERVICE_OPTION_CANCEL_REQUEST
         End If
   End Select
   
   If Not ComputeStatusExpSum(serviceOption) Then
      GoTo BEFORE_EXIT
   End If
   
   If serviceOption = CONST_SERVICE_OPTION_CONFIRM_REQUEST Then
      If Not DeleteExpSum Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not GetExpSum Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelCal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalTmp_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ComputeStatusExpSum(CONST_SERVICE_OPTION_CONFIRM_REQUEST) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteExpSum Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetExpSum Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalTmp_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not DeleteExpSum Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetExpSum Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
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

   Dim frm As frmEMSS478
   
   Set frm = New frmEMSS478
   frm.show vbModal
   
   If Not frm.Selected Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = frm.gOrg_Code
   mskOrgCode.tag = frm.gOrg_ID
   txtOrgName.Text = frm.gOrg_Name
   cboMonth.listindex = CThaiLongToMonthNumber(frm.gMONTH) - 1
   txtYear.Text = frm.gYear
   mSumID = ""
   
   If Not GetExpSum Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode
   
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

Private Sub cmdShowDocInProgress_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS512_1

   Set frm = New frmEMSS512_1
   frm.OrgCode = mskOrgCode.Text
   frm.OrgName = txtOrgName.Text
   frm.Year = txtYear.Text
   frm.Month = cboMonth.Text
   Set frm.DataArray = mCArrBefSum
   
   Load frm
   frm.show vbModal
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdListNoWork_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   If mWarning Then
      frmEMSS400.pFromMenu = bFromMenu
      Call Openform_Child(frmEMSS400)
   End If
   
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

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   If Not mIsExecuting Then
      Call ClearData("mskOrgCode")
      Call SetLocalMode
   End If
   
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
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim OrgCode As String
   Dim OrgSubCode As String
   Dim OrgID As String
   Dim OrgName As String
   
   If Not GetOrg(OrgCode, OrgSubCode, OrgID, OrgName, Format_Org(mskOrgCode.Text, False)) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = Format_Org(OrgCode & OrgSubCode)
   mskOrgCode.tag = OrgID
   txtOrgName.Text = OrgName
   
BEFORE_EXIT:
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

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   
   Call ClearWhenChangeCondition
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtCreateUser.Text = mCArray(grdData.row, CONST_CREATE_USER)
   txtCreateDatetime.Text = mCArray(grdData.row, CONST_CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(grdData.row, CONST_UPDATE_USER)
   txtUpdateDatetime.Text = mCArray(grdData.row, CONST_UPDATE_DATETIME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Click()
On Error GoTo ErrHandle
   
   Call ClearWhenChangeCondition
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call InitializeDateData
   cboMonth.Clear
   For i = 1 To 12
      cboMonth.AddItem LongMonthTH(i)
   Next
   
   cboMonth.listindex = -1
   
   If gUser.Org_Center <> "Y" Then
      mskOrgCode.Text = Format_Org(gUser.Org_Code & gUser.Org_SubCode)
      mskOrgCode.tag = gUser.ORG_ID
      txtOrgName.Text = gUser.ORG_NAME
      cmdOrg.Enabled = False
      mskOrgCode.Enabled = False
   End If
   
   mStatus = ""
   mIsExecuting = False
   mDocInProgress = False
   
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   mskOrgCode.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   cboMonth.TabIndex = Index
   Index = Index + 1
   txtYear.TabIndex = Index
   Index = Index + 1
   cmdShow.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdCal.TabIndex = Index
   Index = Index + 1
   cmdCancelCal.TabIndex = Index
   Index = Index + 1
   cmdCalTmp.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
'   cmdListNoWork.TabIndex = index
'   index = index + 1
   cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.alignment = vbLeftJustify
         obj.InputStyle = eNormal
         obj.maxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      End If
   Next
   
   txtYear.alignment = vbCenter
   txtYear.maxLength = 4
   txtYear.InputStyle = eNumberOnly
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray
   Set mCArrBefSum = New CGrdArray

   Call Grid_Init_Default(grdData, False, False, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วัน-เวลาที่จัดทำ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้จัดทำ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้จัดทำ", 6, jgexAlignLeft)
   
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCArrBefSum.init(BEFSUM.C_COUNT)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitgrdData")
   err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData(Optional ByVal exOption As String)
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name <> exOption Then
            obj.Text = gConstOrgFormat
         End If
         obj.tag = ""
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next
   
   mStatus = ""
   mDocInProgress = False
   
   lblComputeStatus.Caption = ""
   lblReqCancel.Visible = False

   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearWhenChangeCondition()
On Error GoTo ErrHandle
   
   txtComputeUser.Text = ""
   txtComputeDate.Text = ""
   
   mCArray.Clear
   mCGridEx.Rebind
   
   txtCreateUser.Text = ""
   txtCreateDatetime.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDatetime.Text = ""
   
   mStatus = ""
   mDocInProgress = False
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearWhenChangeCondition")
   err.Raise gErrhandler.LastErrNo, "ClearWhenChangeCondition", gErrhandler.LastErrMsg
End Sub

Private Sub SetDefaultInput()
On Error GoTo ErrHandle

   mskOrgCode.Text = Format_Org(mOrgCode)
   Call mskOrgCode_KeyPress(vbKeyReturn)
   cboMonth.listindex = Val(mMonth) - 1
   txtYear.Text = mBDYear
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultInput")
   err.Raise gErrhandler.LastErrNo, "SetDefaultInput", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   cmdCal.Visible = True
   cmdCancelCal.Visible = True
   cmdDelete.Visible = True
   
   cmdCal.Enabled = cBoolTag(cmdCal.tag)
'   cmdCancelCal.enabled = True
   cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
   
   Call ReArrangeButton(mStatus)
   
   Select Case mStatus
      Case COMPUTE_STATUS_O
         lblComputeStatus.Caption = "สถานะ - ร่างสรุปข้อมูล"
         
         cmdCal.Enabled = False
         cmdCalTmp.Enabled = False
         cmdCancelCal.Enabled = cBoolTag(cmdConfirmExpSum.tag)
         
         cmdCal.Caption = "ประมวลผลใหม่"
         cmdCancelCal.Caption = "ยืนยันการประมวลผล"
         
         lblReqCancel.Visible = False
      
      Case COMPUTE_STATUS_D
         lblComputeStatus.Caption = "สถานะ -  ลบร่างสรุปข้อมูล"
         
         cmdCancelCal.Enabled = False
         cmdCalTmp.Enabled = False
         cmdDelete.Enabled = False
         
         cmdCal.Caption = "ประมวลผลใหม่"
         
         lblReqCancel.Visible = False
         
      Case COMPUTE_STATUS_C
         lblComputeStatus.Caption = "สถานะ -  ยืนยันการสรุปข้อมูล"
         
         cmdCal.Enabled = False
         cmdCancelCal.Enabled = cBoolTag(cmdRequestCancel.tag)
         cmdCalTmp.Enabled = False
         cmdDelete.Enabled = False
         
         cmdCal.Caption = "ประมวลผลใหม่"
         cmdCancelCal.Caption = "ขอยกเลิกการสรุปข้อมูล"
         
         lblReqCancel.Visible = False
         
      Case COMPUTE_STATUS_R
         lblComputeStatus.Caption = "สถานะ - ขอยกเลิกการสรุปข้อมูล"
         
         cmdCal.Enabled = False
         cmdDelete.Enabled = False
         
         cmdCal.Caption = "ประมวลผลใหม่"
         
         If gUser.Org_Center = "Y" Then
            If mskOrgCode.tag = gUser.ORG_ID Then
               cmdCancelCal.Enabled = cBoolTag(cmdCancelRequest.tag)
               cmdCancelCal.Caption = "Undo ขอยกเลิกการสรุปข้อมูล"
               cmdCalTmp.Caption = "ยืนยันยกเลิก"
            Else
               cmdCancelCal.Enabled = cBoolTag(cmdConfirmRequest.tag)
               cmdCancelCal.Caption = "ยืนยันการยกเลิก"
               cmdCalTmp.Caption = "ยืนยันยกเลิก"
            End If
         Else
            cmdCancelCal.Enabled = cBoolTag(cmdCancelRequest.tag)
            cmdCancelCal.Caption = "Undo ยืนยันการยกเลิก"
            cmdCalTmp.Caption = "ยืนยันยกเลิก"
         End If
         lblReqCancel.Visible = True
         
      Case COMPUTE_STATUS_U
         lblComputeStatus.Caption = "สถานะ -  ยกเลิกการสรุปข้อมูล "
         
         cmdCancelCal.Enabled = False
         cmdCalTmp.Enabled = False
         cmdDelete.Enabled = False
         
         cmdCal.Caption = "ประมวลผลใหม่"
         
         lblReqCancel.Visible = False

      Case Else:
         lblComputeStatus.Caption = ""
         
         cmdCal.Enabled = False Or (mDocInProgress And cBoolTag(cmdCal.tag))
         cmdCancelCal.Enabled = False
         cmdCalTmp.Enabled = False
         cmdDelete.Enabled = False
         
         cmdCal.Visible = False Or mDocInProgress
         cmdDelete.Visible = False
         cmdCalTmp.Visible = False
         cmdCancelCal.Visible = False
         
         lblReqCancel.Visible = False
   End Select
   
   cmdShowDocInProgress.Visible = mDocInProgress
   cmdShowDocInProgress.Enabled = cBoolTag(cmdCal.tag) And mDocInProgress
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ReArrangeButton(Status As String)
On Error GoTo ErrHandle
   
   Dim flag As Boolean
   
   If gUser.Org_Center = "Y" And mskOrgCode.tag = gUser.ORG_ID Then
      flag = True
   Else
      flag = False
   End If
   
   'True สำหรับกรณี หน่วยงานส่วนกลางทำการสรุปข้อมูลของส่วนกลางเอง
   'False สำหรับกรณีอื่นๆ
   
   Select Case flag
      Case True
         cmdCalTmp.Enabled = cBoolTag(cmdConfirmRequest.tag)
         cmdCalTmp.Visible = True
      
         cmdCal.Left = CONST_BUTTON_LEFT_INIT
         cmdCancelCal.Left = cmdCal.Left + cmdCal.width + CONST_BUTTON_GAP
         cmdCalTmp.Left = cmdCancelCal.Left + cmdCancelCal.width + CONST_BUTTON_GAP
         cmdDelete.Left = cmdCalTmp.Left + cmdCalTmp.width + CONST_BUTTON_GAP
         cmdSearch.Left = cmdDelete.Left + cmdDelete.width + CONST_BUTTON_GAP
         cmdShowDocInProgress.Left = cmdSearch.Left + cmdSearch.width + CONST_BUTTON_GAP
         
      Case False
         cmdCalTmp.Enabled = False
         cmdCalTmp.Visible = False
      
         cmdCal.Left = CONST_BUTTON_LEFT_INIT
         cmdCancelCal.Left = cmdCal.Left + cmdCal.width + CONST_BUTTON_GAP
         cmdDelete.Left = cmdCancelCal.Left + cmdCancelCal.width + CONST_BUTTON_GAP
         cmdSearch.Left = cmdDelete.Left + cmdDelete.width + CONST_BUTTON_GAP
         cmdShowDocInProgress.Left = cmdSearch.Left + cmdSearch.width + CONST_BUTTON_GAP
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReArrangeButton")
   err.Raise gErrhandler.LastErrNo, "ReArrangeButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   ValidateData = False
   
'   If GetLenght(mOrgID) = 0 Then
'      MsgBox GetMsg(Missing_Data, lblOrg.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.Enabled = True
'      If mskOrgCode.Enabled Then
'         mskOrgCode.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   If Not Global_Validate_OrgCode(mskOrgCode, txtOrgName, lblOrg.Caption) Then
      mLock.UnlockUI
      Call CtrlSetFocus(mskOrgCode)
      GoTo BEFORE_EXIT
   End If
   
   If cboMonth.listindex = -1 Then
      MsgBox GetMsg(Require_Data_Combo, lblMonth.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboMonth.Enabled Then
         cboMonth.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If GetLenght(txtYear.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblYear.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf GetLenght(txtYear.Text) < 4 Then
      MsgBox GetMsg(Invalid_Data, lblYear.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function GetExpSum() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strMsg As String
   Dim sSumMonth As String
   
   Dim cls As clsPipeData
   Dim pData() As String
   Dim lngRowCount As Long
   Dim i As Integer
   Dim bShowDataNotFound As Boolean
   
   GetExpSum = False
   
   strServiceName = "E4_GetExpSum"
   
   mCArray.Clear
   mCGridEx.Rebind
   mStatus = ""

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYearFromYearMonth(Format$(CThaiLongToMonthNumber(Trim$(cboMonth.Text)), "00"), Trim$(txtYear.Text))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", GetYearMonth(cboMonth.Text, txtYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "SUM_ID", mSumID) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRetCode = SASDGetValue(gSASc, lngSout, "RET_CODE")
   If lngRetCode = RET_DATA_NOT_FOUND Then
      strMsg = " การสรุปค่าใช้จ่ายการซ่อมประจำเดือนของ " & txtOrgName.Text & _
                  vbNewLine & " กรุณาจัดการสรุปค่าใช้จ่ายการซ่อม ของเดือน " & _
                  cboMonth.Text & " ปี " & txtYear.Text & vbNewLine & _
                  "หรือ เปลี่ยนแปลงเงื่อนไขในการแสดงข้อมูล"
      cmdCal.Visible = True
      cmdCal.Enabled = True
   End If
   
   If mWarning Then
      bShowDataNotFound = False
   Else
      bShowDataNotFound = True
   End If
   
   
   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, bShowDataNotFound, strMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   If mWarning And Not mDefaultInput Then
        mskOrgCode.Text = Format_OrgAddress(SASDGetValue(gSASc, lngSout, "ORG_FULLCODE"))
        mskOrgCode.tag = SASDGetValue(gSASc, lngSout, "ORG_ID")
        txtOrgName.Text = SASDGetValue(gSASc, lngSout, "ORG_NAME")
        txtYear.Text = SASDGetValue(gSASc, lngSout, "SUM_YEAR")
        sSumMonth = Trim(SASDGetValue(gSASc, lngSout, "SUM_MONTH"))
        If Len(sSumMonth) > 0 Then
         cboMonth.Text = sSumMonth
        End If
   End If
   
   mSumID = SASDGetValue(gSASc, lngSout, "SUM_ID")
   lngRowCount = CLng(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   
   ReDim pData(CONST_COL_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSASc, Enum_PipeType.ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_COMPUTE_DATE, "COMPUTE_DATE")
      Call .SetValue(CONST_COMPUTE_STATUS, "COMPUTE_STATUS")
      Call .SetValue(CONST_COMPUTE_STATUS_DESC, "COMPUTE_DESC")
      Call .SetValue(CONST_CREATE_ORG_CODE, "CREATE_ORG_CODE")
      Call .SetValue(CONST_CREATE_ORG_SUBCODE, "CREATE_ORG_SUBCODE")
      Call .SetValue(CONST_CREATE_ORG_NAME, "CREATE_ORG_NAME")
      Call .SetValue(CONST_CREATE_USER, "CREATE_USER")
      Call .SetValue(CONST_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(CONST_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(CONST_UPDATE_DATETIME, "UPDATE_DATETIME")
      
      For i = 1 To lngRowCount
         pData(CONST_SEQUENCE) = i
         pData(CONST_COMPUTE_DATE) = ThaiDate(.GetValue(CONST_COMPUTE_DATE))
         pData(CONST_COMPUTE_STATUS) = .GetValue(CONST_COMPUTE_STATUS)
         pData(CONST_COMPUTE_STATUS_DESC) = .GetValue(CONST_COMPUTE_STATUS_DESC)
         pData(CONST_CREATE_ORG_CODE) = .GetValue(CONST_CREATE_ORG_CODE)
         pData(CONST_CREATE_ORG_SUBCODE) = .GetValue(CONST_CREATE_ORG_SUBCODE)
         pData(CONST_CREATE_ORG_NAME) = .GetValue(CONST_CREATE_ORG_NAME)
         pData(CONST_CREATE_USER) = .GetValue(CONST_CREATE_USER)
         pData(CONST_CREATE_DATETIME) = ThaiDate(.GetValue(CONST_CREATE_DATETIME))
         pData(CONST_UPDATE_USER) = .GetValue(CONST_UPDATE_USER)
         pData(CONST_UPDATE_DATETIME) = ThaiDate(.GetValue(CONST_UPDATE_DATETIME))
         pData(CONST_CREATE_ORG_FULL_NAME) = pData(CONST_CREATE_ORG_CODE) & "-" & pData(CONST_CREATE_ORG_SUBCODE) & " " & pData(CONST_CREATE_ORG_NAME)
         mCArray.Add (pData)
      Next i
      
      mCGridEx.Rebind
      
   End With
   
   mStatus = pData(CONST_COMPUTE_STATUS)
   txtComputeDate.Text = pData(CONST_COMPUTE_DATE)
   txtComputeUser.Text = pData(CONST_CREATE_USER)
   
   GetExpSum = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetExpSum")
   err.Raise gErrhandler.LastErrNo, "GetExpSum", gErrhandler.LastErrMsg
End Function

Private Function InsertSumExp() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   InsertSumExp = False
   
   strServiceName = "E4_InsSumExp"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mskOrgCode.tag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYearFromYearMonth(Format$(CThaiLongToMonthNumber(Trim$(cboMonth.Text)), "00"), Trim$(txtYear.Text))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", GetYearMonth(cboMonth.Text, txtYear.Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Insert(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   InsertSumExp = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertSumExp")
   err.Raise gErrhandler.LastErrNo, "InsertSumExp", gErrhandler.LastErrMsg
End Function

Private Function DeleteExpSum() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   DeleteExpSum = False
   
   strServiceName = "E4_DelExpSum"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, lngSin, "SUM_ID", mSumID) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Delete(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteExpSum = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteExpSum")
   err.Raise gErrhandler.LastErrNo, "DeleteExpSum", gErrhandler.LastErrMsg
End Function

Private Function ComputeStatusExpSum(ByVal pServiceOption As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   ComputeStatusExpSum = False
   
   strServiceName = "E4_ComputeStatusExpSum"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", pServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SUM_ID", mSumID) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   ComputeStatusExpSum = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ComputeStatusExpSum")
   err.Raise gErrhandler.LastErrNo, "ComputeStatusExpSum", gErrhandler.LastErrMsg
End Function

Private Function ListBeforeSummary(ByRef isEOF As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strMsg As String
   
   Dim cls As clsPipeData
   Dim pData() As String
   Dim lngRowCount As Long
   Dim i As Integer
   
   ListBeforeSummary = False
   
   strServiceName = "E4_LstBeforeSum"
   
   mCArrBefSum.Clear

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", GetYearMonth(cboMonth.Text, txtYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg) Then GoTo BEFORE_EXIT
   
   If lngRetCode = RET_DATA_NOT_FOUND Then
      isEOF = True
      ListBeforeSummary = True
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = CLng(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   
   ReDim pData(CONST_COL_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSASc, Enum_PipeType.ColumnPipe, lngRowCount, BEFSUM.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(BEFSUM.C_APP_TYPE, "APP_TYPE")
      Call .SetValue(BEFSUM.C_DOC_TYPE, "DOC_TYPE")
      Call .SetValue(BEFSUM.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(BEFSUM.C_DOC_NO, "DOC_NO")
      Call .SetValue(BEFSUM.C_DOH_NO, "DOH_NO")
      
      For i = 1 To lngRowCount
         pData(BEFSUM.C_SEQ) = i
         pData(BEFSUM.C_APP_TYPE) = .GetValue(BEFSUM.C_APP_TYPE)
         pData(BEFSUM.C_DOC_TYPE) = .GetValue(BEFSUM.C_DOC_TYPE)
         pData(BEFSUM.C_DOC_DATE) = ThaiDate(.GetValue(BEFSUM.C_DOC_DATE))
         pData(BEFSUM.C_DOC_NO) = .GetValue(BEFSUM.C_DOC_NO)
         pData(BEFSUM.C_DOH_NO) = Format_Machine(.GetValue(BEFSUM.C_DOH_NO))
         
         mCArrBefSum.Add (pData)
      Next i
      
   End With
   
   ListBeforeSummary = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListBeforeSummary")
   err.Raise gErrhandler.LastErrNo, "ListBeforeSummary", gErrhandler.LastErrMsg
End Function

Private Function GetYearMonth(pMonth As String, pYear As String) As String
On Error GoTo ErrHandle

   Dim Month
   GetYearMonth = ""
   Month = Format$(CThaiLongToMonthNumber(Trim$(pMonth)), "00")
   
   GetYearMonth = Trim$(pYear) & Month
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetYearMonth")
   err.Raise gErrhandler.LastErrNo, "GetYearMonth", gErrhandler.LastErrMsg
End Function

Private Function GetBudgetYearFromYearMonth(ByVal pMonth As String, ByVal pBudgetYear As String) As String
On Error GoTo ErrHandle

   Dim strDate As String
   Dim intMonth As Integer
   
   If Not IsNumeric(pMonth) Or Not IsNumeric(pBudgetYear) Then
      GetBudgetYearFromYearMonth = ""
      GoTo BEFORE_EXIT
   End If
   
   intMonth = CInt(pMonth)
   
   If intMonth >= 10 And intMonth <= 12 Then
      GetBudgetYearFromYearMonth = CStr(Val(pBudgetYear) + 1)
   ElseIf intMonth >= 1 And intMonth <= 9 Then
      GetBudgetYearFromYearMonth = pBudgetYear
   Else
      GetBudgetYearFromYearMonth = ""
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBudgetYearFromYearMonth")
   err.Raise gErrhandler.LastErrNo, "GetBudgetYearFromYearMonth", gErrhandler.LastErrMsg
End Function
   
   
