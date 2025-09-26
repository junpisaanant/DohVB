VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS205 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8460
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   13500
   LinkTopic       =   "Form1"
   ScaleHeight     =   8460
   ScaleWidth      =   13500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdTMpUndo 
      Caption         =   "."
      Height          =   375
      Left            =   6690
      TabIndex        =   36
      Top             =   6720
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.CommandButton cmdTmpConfirm 
      Caption         =   "."
      Height          =   375
      Left            =   7020
      TabIndex        =   35
      Top             =   6720
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.CommandButton cmdTmpConfCancel 
      Caption         =   "."
      Height          =   375
      Left            =   6360
      TabIndex        =   34
      Top             =   6720
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.CommandButton cmdTmpREqCancel 
      Caption         =   "."
      Height          =   375
      Left            =   6030
      TabIndex        =   33
      Top             =   6720
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.CommandButton cmdTmp 
      Caption         =   "ยืนยันยกเลิก"
      Height          =   375
      Left            =   1290
      TabIndex        =   32
      Top             =   6720
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdListNoWork 
      Caption         =   "เครื่องจักรกลที่ไม่มีรายงานการใช้งาน"
      Height          =   375
      Left            =   7380
      TabIndex        =   26
      Top             =   6720
      Width           =   3000
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4800
      TabIndex        =   7
      Top             =   6720
      Width           =   1200
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10440
      TabIndex        =   8
      Top             =   6720
      Width           =   1200
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   9
      Top             =   -90
      Width           =   11655
      Begin VB.Frame fmeMain 
         BackColor       =   &H00E8EFE0&
         Height          =   3345
         Left            =   150
         TabIndex        =   19
         Top             =   150
         Width           =   11370
         Begin VB.CommandButton cmdShowGrid 
            Caption         =   "ไม่แสดงประวัติ"
            Height          =   375
            Left            =   120
            TabIndex        =   37
            Top             =   2850
            Width           =   1575
         End
         Begin EMS.SmartTextBox txtComputeUser 
            Height          =   315
            Left            =   2340
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   1410
            Width           =   2205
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
         Begin VB.CommandButton cmdGetCalRent 
            Caption         =   "แสดงข้อมูล"
            Height          =   315
            Left            =   9030
            TabIndex        =   3
            Top             =   690
            Width           =   1335
         End
         Begin VB.CommandButton cmdOrg_id 
            Caption         =   "..."
            Height          =   300
            Left            =   3220
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   690
            Width           =   315
         End
         Begin VB.ComboBox cboSetMonth 
            Height          =   315
            Left            =   2340
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   1050
            Width           =   1515
         End
         Begin EMS.SmartTextBox txtOrg_name 
            Height          =   315
            Left            =   3600
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   690
            Width           =   5025
            _ExtentX        =   8864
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
            TabIndex        =   2
            Top             =   1050
            Width           =   855
            _ExtentX        =   1508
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
         Begin MSMask.MaskEdBox mskOrg_code 
            Height          =   300
            Left            =   2340
            TabIndex        =   0
            Top             =   690
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtComputeDate 
            Height          =   315
            Left            =   5460
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   1410
            Width           =   3165
            _ExtentX        =   5583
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
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่จัดทำ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4170
            TabIndex        =   28
            Top             =   1470
            Width           =   1215
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้จัดทำ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1670
            TabIndex        =   27
            Top             =   1470
            Width           =   615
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
            Height          =   825
            Left            =   360
            TabIndex        =   25
            Top             =   1920
            Width           =   10485
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "พ.ศ."
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5055
            TabIndex        =   23
            Top             =   1080
            Width           =   330
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   360
            TabIndex        =   21
            Top             =   690
            Width           =   1935
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "เดือนที่สรุปข้อมูล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1080
            TabIndex        =   20
            Top             =   1080
            Width           =   1215
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   345
         Left            =   180
         TabIndex        =   10
         Top             =   6360
         Width           =   11295
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   720
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   15
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3540
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   15
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   15
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9300
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   15
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   18
            Top             =   60
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   17
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2880
            TabIndex        =   16
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Index           =   0
            Left            =   180
            TabIndex        =   15
            Top             =   60
            Width           =   555
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2775
         Left            =   150
         TabIndex        =   4
         Top             =   3540
         Width           =   11355
         _ExtentX        =   20029
         _ExtentY        =   4895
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
         FormatStyle(1)  =   "frmEMSS205.frx":0000
         FormatStyle(2)  =   "frmEMSS205.frx":015C
         FormatStyle(3)  =   "frmEMSS205.frx":020C
         FormatStyle(4)  =   "frmEMSS205.frx":02C0
         FormatStyle(5)  =   "frmEMSS205.frx":0398
         FormatStyle(6)  =   "frmEMSS205.frx":0450
         FormatStyle(7)  =   "frmEMSS205.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS205.frx":0550
      End
   End
   Begin VB.CommandButton cmdCal 
      Caption         =   "สรุปข้อมูล"
      Height          =   375
      Left            =   30
      TabIndex        =   5
      Top             =   6720
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบข้อมูล"
      Height          =   375
      Left            =   3540
      TabIndex        =   31
      Top             =   6720
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdCancel_Cal 
      Caption         =   "ขอยกเลิกการสรุปข้อมูล"
      Height          =   375
      Left            =   1290
      TabIndex        =   6
      Top             =   6720
      Visible         =   0   'False
      Width           =   2200
   End
End
Attribute VB_Name = "frmEMSS205"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI

Private mSCREEN_NO As String

Private Const MODULE_NAME = "frmEMSS205"
Private Const SCREEN_ID = "EMSS205"
Private Const TITLE_NAME = "การสรุปข้อมูลสถิติเช่า/ใช้ เครื่องจักรกล"

Private Const CONST_COL_COUNT = 12
Private Const CONST_SEQ = 0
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

Private Const HEIGHT_FRAME_NOT_SHOW_GRID = 6175
Private Const HEIGHT_FRAME_SHOW_GRID = 3345 '3825
Private Const POSITION_BTN_SHOW_GRID_Y = 2850 '3330
Private Const POSITION_BTN_NOT_SHOW_GRID_Y = 5680

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mORG_ID As String
Private mBUDGET_YEAR As String
Private mCAL_RENT_ID As String
Private mStatus As String
Private Const STARTDATE As String = "01"
Private mUnload As Boolean
Private mCheckcal As Boolean
Private mShowGrid As Boolean
Private mIsCallFromLogin As Boolean
Private mIsHaveWarnCount As Boolean
Private mCalMonth As Integer
Private mCalYear As Integer

Private mEC1Array As CgrdArray
Private Enum COL_ERR
   C_SEQ_NO = 0
   C_DOH_DATE
   C_DOH_NO
   C_DOC_NO
   C_RENT_TYPE
   C_DOH_ID
   C_COL_COUNT
End Enum

Public Property Let CallFromLogin(value As Boolean)
   mIsCallFromLogin = value
End Property

Public Property Let HaveWarnCount(value As Boolean)
   mIsHaveWarnCount = value
End Property

Public Property Let CalMonth(value As Integer)
   mCalMonth = value
End Property

Public Property Let CalYear(value As Integer)
   mCalYear = value
End Property

Private Sub cboSetMonth_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSetMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle
   
   txtComputeDate.Text = ""
   txtComputeUser.Text = ""
   mCAL_RENT_ID = ""
   txtUpdateDate.Text = ""
   txtUpdateUser.Text = ""
   txtCreateDate.Text = ""
   txtCreateUser.Text = ""
   cmdCal.Enabled = False
   cmdCal.Visible = False
   cmdCancel_Cal.Enabled = False
   cmdCancel_Cal.Visible = False
    
   cmdListNoWork.Visible = False
   cmdListNoWork.Enabled = False
   cmdCal.Enabled = False
   cmdCancel_Cal.Enabled = False
   cmdTmp.Enabled = False
   cmdDelete.Enabled = False
   
   cmdCal.Visible = False
   cmdCancel_Cal.Visible = False
   cmdTmp.Visible = False
   cmdDelete.Visible = False
   
'   Call ReArrangeButton
   
   If mArray.ItemCount >= 1 Then
      mArray.Clear
      mGridEX.Rebind
   End If

'   mskOrg_code.Text = Format_Org(gUser.ORG_CODE & gUser.Org_SubCode)
'   txtOrg_name.Text = gUser.Org_Name
'   mORG_ID = gUser.Org_ID
      
   mStatus = ""
   lblComputeStatus.Caption = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub cboSetMonth_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearData
   If mCheckcal = True Then GoTo BEFORE_EXIT
   'Call MycmdSearch_Click
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSetMonth_Click")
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

   Call MycmdCal_Click
   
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

Private Sub MycmdCal_Click()
On Error GoTo ErrHandle

   If Not Validate_Data Then GoTo BEFORE_EXIT
   If Not ValidateEC1 Then GoTo BEFORE_EXIT
   If Not Cal_Rent_Data Then GoTo BEFORE_EXIT
   Call GetResMsg(0, "สรุปข้อมูลเรียบร้อยแล้ว", , vbInformation, MSG_TITLE_EXCLAMATION)
   
   Call GetCalRent
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdCal_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdCal_Click", gErrhandler.LastErrMsg
End Sub

Private Function ValidateEC1() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RowCount As Long
Dim cls As clsPipeData
Dim i As Long
Dim pData() As String

ValidateEC1 = False

mEC1Array.Clear
Call mEC1Array.init(COL_ERR.C_COL_COUNT)

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_LstDohIdNoEC1", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   sData = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   RowCount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, RowCount, COL_ERR.C_COL_COUNT, rcode) Then
       ValidateEC1 = True
       GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL_ERR.C_DOH_DATE, "DOH_DATE")
   Call cls.SetValue(COL_ERR.C_DOH_NO, "DOH_NO")
   Call cls.SetValue(COL_ERR.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL_ERR.C_RENT_TYPE, "RENT_TYPE")
   Call cls.SetValue(COL_ERR.C_DOH_ID, "DOH_ID")

   For i = 1 To RowCount
      ReDim pData(COL_ERR.C_COL_COUNT) As String
      pData(COL_ERR.C_SEQ_NO) = i
      pData(COL_ERR.C_DOH_DATE) = ThaiDate(cls.GetValue(COL_ERR.C_DOH_DATE))
      pData(COL_ERR.C_DOH_NO) = Format_Machine(cls.GetValue(COL_ERR.C_DOH_NO))
      pData(COL_ERR.C_DOC_NO) = cls.GetValue(COL_ERR.C_DOC_NO)
      pData(COL_ERR.C_RENT_TYPE) = cls.GetValue(COL_ERR.C_RENT_TYPE)
      pData(COL_ERR.C_DOH_ID) = cls.GetValue(COL_ERR.C_DOH_ID)
      
      mEC1Array.Add pData
   Next i
   
   If RowCount > 0 Then
      Call GetResMsg(0, "มีเครื่องจักรกลที่ยังไม่ทำรายงานการใช้งาน ", , vbExclamation, MSG_TITLE_INFORMATION)
      mLock.UnlockUI
      If cmdListNoWork.Enabled Then cmdListNoWork.SetFocus
      GoTo BEFORE_EXIT
   End If
   
ValidateEC1 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEC1")
   Err.Raise gErrhandler.LastErrNo, "ValidateEC1", gErrhandler.LastErrMsg
End Function

Private Function Cal_Rent_Data() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String: Dim pMsg As String: Dim pMsgDetail As String
Dim sMOUNT As String: Dim sYEAR_MONTH As String: Dim sRENT_ORG_ID As String
Dim sBUDGET_YEAR As String
Cal_Rent_Data = False

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_CalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

   Cal_Rent_Data = True
      

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Cal_Rent_Data")
   Err.Raise gErrhandler.LastErrNo, "Cal_Rent_Data", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
     

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วัน-เวลาที่จัดทำ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้จัดทำ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้จัดทำ", 3, jgexAlignLeft)
  
   m_TotalWidth = 24

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mArray.init(CONST_COL_COUNT)

   Call mGridEX.InitObject(grdData, mArray, , False)

   grdData.Columns(CONST_SEQ + 1).Width = 1065
   grdData.Columns(CONST_COMPUTE_DATE + 1).Width = 2040
   grdData.Columns(CONST_COMPUTE_STATUS_DESC + 1).Width = 2400
   grdData.Columns(CONST_CREATE_USER + 1).Width = 1725
   grdData.Columns(CONST_CREATE_ORG_FULL_NAME + 1).Width = 3585


   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   
   grdData.AllowEdit = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim sOrg_name As String
Dim sOrg_ID As String
Dim sMonth As String
Dim sYear As String

Dim i As Long

   Validate_Data = False
   
   If Not Validate_Org(mskOrg_code, , Label12.Caption) Then mLock.UnlockUI: If mskOrg_code.Enabled Then mskOrg_code.SetFocus: GoTo BEFORE_EXIT
   
   If Trim$(txtOrg_name.Text) = "" Or mORG_ID = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label12.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg_code.Enabled Then mskOrg_code.SetFocus
      GoTo BEFORE_EXIT
   End If
   cboSetMonth.listindex = GetListIndexByText(cboSetMonth)
    
   If cboSetMonth.listindex = -1 Then                'งวดภาษี
      Call GetResMsg(0, GetMsg(Missing_Data, Label9.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboSetMonth.Enabled Then cboSetMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
   If cboSetMonth.listindex = -1 And Trim$(cboSetMonth.Text) <> "" Then                'งวดภาษี
      Call GetResMsg(0, GetMsg(Invalid_Data, Label9.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboSetMonth.Enabled Then cboSetMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sMonth = Mid$(gCurrentDateTime, 6, 2)
   sYear = Mid$(gCurrentDateTime, 1, 4)
   sYear = val(sYear) + 543
  
   If Trim$(txtYear.Text) = "" Then 'ปี
      Call GetResMsg(0, GetMsg(Missing_Data, Label3.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If val(sYear) = Trim$(txtYear.Text) Then
      If val(sMonth) = cboSetMonth.listindex + 1 Then
         Call GetResMsg(0, "ยังไม่ถึงสิ้นเดือนที่ทำการสรุปข้อมูล", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboSetMonth.Enabled Then cboSetMonth.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(sMonth) < cboSetMonth.listindex + 1 Then
         Call GetResMsg(0, "ยังไม่ถึงเดือนที่ทำการสรุปข้อมูล", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboSetMonth.Enabled Then cboSetMonth.SetFocus
         GoTo BEFORE_EXIT
      End If
   ElseIf val(sYear) < Trim$(txtYear.Text) Then
      Call GetResMsg(0, "ปี พ.ศ. ไม่ถูกต้อง", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel_Cal_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If gUser.Org_Center = "Y" Then
      If mORG_ID = gUser.ORG_ID And mStatus = COMPUTE_STATUS_R Then
         Call MycmdCancel_Cal_Click
      Else
         If mStatus = COMPUTE_STATUS_O Or mStatus = COMPUTE_STATUS_C Then
            Call MycmdCancel_Cal_Click
         Else
            If Not DeleteCalRent Then GoTo BEFORE_EXIT
            If Not GetCalRent Then GoTo BEFORE_EXIT
         End If
      End If
   Else
      Call MycmdCancel_Cal_Click
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Cal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub ShowGrid(ByVal show As Boolean)
On Error GoTo ErrHandle
   
   mShowGrid = show
   
   If mShowGrid Then
      fmeMain.Height = HEIGHT_FRAME_SHOW_GRID
      cmdShowGrid.Caption = "ซ่อนประวัติ"
      cmdShowGrid.top = POSITION_BTN_SHOW_GRID_Y
   Else
      fmeMain.Height = HEIGHT_FRAME_NOT_SHOW_GRID
      cmdShowGrid.Caption = "แสดงประวัติ"
      cmdShowGrid.top = POSITION_BTN_NOT_SHOW_GRID_Y
   End If
   
   grdData.Visible = show
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ShowGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdShowGrid_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ShowGrid (Not mShowGrid)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdShowGrid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdTmp_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If gUser.Org_Center = "Y" And mORG_ID = gUser.ORG_ID Then
      If Not DeleteCalRent(False) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not GetCalRent Then
         GoTo BEFORE_EXIT
      End If
   End If
   Call GetResMsg(0, "ยืนยันยกเลิกการสรุปข้อมูลเรียบร้อยแล้ว", , vbInformation, MSG_TITLE_EXCLAMATION)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Cal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub MycmdCancel_Cal_Click()
On Error GoTo ErrHandle

   If Not Validate_Data Then GoTo BEFORE_EXIT
   If Not Cancel_Cal_Rent_Data Then GoTo BEFORE_EXIT
   Call GetResMsg(0, cmdCancel_Cal.Caption & "เรียบร้อยแล้ว", , vbInformation, MSG_TITLE_EXCLAMATION)

   Call GetCalRent

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdCancel_Cal_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdCancel_Cal_Click", gErrhandler.LastErrMsg
End Sub

Private Function Cancel_Cal_Rent_Data() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Cancel_Cal_Rent_Data = False

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
   If mStatus = COMPUTE_STATUS_C Then
      If Not SASDAddVar(gSASc, pSASD, "COMPUTE_STATUS", COMPUTE_STATUS_R) Then GoTo BEFORE_EXIT
   ElseIf mStatus = COMPUTE_STATUS_O Then
      If Not SASDAddVar(gSASc, pSASD, "COMPUTE_STATUS", COMPUTE_STATUS_C) Then GoTo BEFORE_EXIT
   ElseIf mStatus = COMPUTE_STATUS_R Then
      If Not SASDAddVar(gSASc, pSASD, "COMPUTE_STATUS", COMPUTE_STATUS_C) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, "E2_UpdStatusCalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

   Cancel_Cal_Rent_Data = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Cancel_Cal_Rent_Data")
   Err.Raise gErrhandler.LastErrNo, "Cancel_Cal_Rent_Data", gErrhandler.LastErrMsg
End Function

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ต้องการลบข้อมูลหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
        GoTo BEFORE_EXIT
   End If
   If Not DeleteCalRent Then GoTo BEFORE_EXIT
   Call GetCalRent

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
      
   If mIsCallFromLogin = True Then
      If mIsHaveWarnCount = True Then
         Call frmMain.ShowWarning(1)
      Else
         Call Openform_Child(frmEMSM201, , True)
         If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
            frmEMSM201.stbMainMenu.Selected(1) = True
         Else
            frmEMSM201.stbMainMenu.Selected(0) = True
         End If
      End If
   End If

   mUnload = True
   Unload Me
   mUnload = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdLocation_Comput_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmEMSS229.show 1
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdLocation_Comput_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function GetYearMonth(YEAR As String, longMonthonth As String) As String
On Error GoTo ErrHandle
Dim month
   GetYearMonth = ""
   month = CThaiLongToMonthNumber(Trim$(longMonthonth))
   
   If Len(month) <> 2 Then month = "0" & month
   
   GetYearMonth = Trim$(YEAR) & month
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetYearMonth")
   Err.Raise gErrhandler.LastErrNo, "GetYearMonth", gErrhandler.LastErrMsg
End Function
Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim sYearMonth As String
   Dim sUserDate As String
   Dim sBudgetYear As String
   
   sYearMonth = GetYearMonth(txtYear.Text, cboSetMonth.Text)
   sUserDate = "01" & "/" & Mid(sYearMonth, 5, 2) & "/" & Mid(sYearMonth, 1, 4)
   sBudgetYear = GetBudgetYear(sUserDate)
   
   AddVar = False
   pSASD = gSASc.SASDAlloc
   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "OWN_ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH", sYearMonth) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSASc, pSASD, "COMPUTE_STATUS", sCAL_RENT_ID) Then GoTo BEFORE_EXIT

AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Sub cmdGetCalRent_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not Validate_Data Then GoTo BEFORE_EXIT
   Call GetCalRent
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdGetCalRent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function DeleteCalRent(Optional bMsgAlert As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pCode As Long
Dim sData As String
DeleteCalRent = False

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
   If mStatus = COMPUTE_STATUS_O Then
      If Not SASDAddVar(gSASc, pSASD, "COMPUTE_STATUS", COMPUTE_STATUS_D) Then GoTo BEFORE_EXIT
   ElseIf mStatus = COMPUTE_STATUS_R Then
      If Not SASDAddVar(gSASc, pSASD, "COMPUTE_STATUS", COMPUTE_STATUS_U) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, "E2_DelCalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT) Then GoTo BEFORE_EXIT
      
   If Not SASDShow_Return_Delete(gSASc, rcode, pCode) Then GoTo BEFORE_EXIT
   
   If bMsgAlert Then
      Call GetResMsg(0, cmdDelete.Caption & "เรียบร้อยแล้ว", , vbInformation, MSG_TITLE_EXCLAMATION)
   End If
   
DeleteCalRent = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteCalRent")
   Err.Raise gErrhandler.LastErrNo, "DeleteCalRent", gErrhandler.LastErrMsg
End Function
Private Function LoadDataCalRent(Optional ByRef pCode As Long, Optional ByRef pMsgDetail As String) As Boolean
On Error GoTo ErrHandle
LoadDataCalRent = False
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData() As String
Dim cls As clsPipeData
Dim RowCount As Long
Dim i As Long
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
    If Not CallService(gSASc, "E2_GetCalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT) Then GoTo BEFORE_EXIT

   'Check data
   pCode = SASDGetValue(gSASc, rcode, "RET_CODE")
   If pCode = RET_DATA_NOT_FOUND Then
      pMsgDetail = " ไม่พบข้อมูลสรุปสถิติเช่า/ใช้ ของเดือน " & cboSetMonth.Text & " ปี " & _
                     txtYear.Text & " ต้องการสรุปข้อมูลหรือไม่"
   Else
      pMsgDetail = ""
   End If
   


   If pCode <> RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSASc, rcode, pCode, , , pMsgDetail) Then GoTo BEFORE_EXIT
   End If
   
   sData = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   RowCount = val(sData)

'   txtCreateUser.Text = SASDGetValue(gSASc, rcode, "CREATE_USER")
'   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, rcode, "CREATE_DATETIME"))
'   txtUpdateUser.Text = SASDGetValue(gSASc, rcode, "UPDATE_USER")
'   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, rcode, "UPDATE_DATETIME"))

   If RowCount < 1 Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_COMPUTE_DATE, "COMPUTE_DATE")
   Call cls.SetValue(CONST_COMPUTE_STATUS, "COMPUTE_STATUS")
   Call cls.SetValue(CONST_COMPUTE_STATUS_DESC, "COMPUTE_DESC")
   Call cls.SetValue(CONST_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(CONST_CREATE_ORG_CODE, "CREATE_ORG_CODE")
   Call cls.SetValue(CONST_CREATE_ORG_SUBCODE, "CREATE_ORG_SUBCODE")
   Call cls.SetValue(CONST_CREATE_ORG_NAME, "CREATE_ORG_NAME")

   Call cls.SetValue(CONST_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(CONST_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(CONST_UPDATE_DATETIME, "UPDATE_DATETIME")

   ReDim pData(CONST_COL_COUNT - 1) As String
 
   mArray.Clear
   For i = 1 To RowCount
      pData(CONST_SEQ) = i
      pData(CONST_COMPUTE_DATE) = UserDateToThai(cls.GetValue(CONST_COMPUTE_DATE))
      pData(CONST_COMPUTE_STATUS) = cls.GetValue(CONST_COMPUTE_STATUS)
      pData(CONST_COMPUTE_STATUS_DESC) = cls.GetValue(CONST_COMPUTE_STATUS_DESC)
      pData(CONST_CREATE_USER) = cls.GetValue(CONST_CREATE_USER)
      pData(CONST_CREATE_ORG_CODE) = cls.GetValue(CONST_CREATE_ORG_CODE)
      pData(CONST_CREATE_ORG_SUBCODE) = cls.GetValue(CONST_CREATE_ORG_SUBCODE)
      pData(CONST_CREATE_ORG_NAME) = cls.GetValue(CONST_CREATE_ORG_NAME)
      pData(CONST_CREATE_DATETIME) = cls.GetValue(CONST_CREATE_DATETIME)
      pData(CONST_UPDATE_USER) = cls.GetValue(CONST_UPDATE_USER)
      pData(CONST_UPDATE_DATETIME) = cls.GetValue(CONST_UPDATE_DATETIME)
      pData(CONST_CREATE_ORG_FULL_NAME) = pData(CONST_CREATE_ORG_CODE) & "-" & _
                                           pData(CONST_CREATE_ORG_SUBCODE) & " " & _
                                           pData(CONST_CREATE_ORG_NAME)
      mArray.Add pData
   Next i
   mGridEX.Rebind
   mGridEX.MoveLast
   
   mStatus = pData(CONST_COMPUTE_STATUS)
   txtComputeDate.Text = pData(CONST_COMPUTE_DATE)
   txtComputeUser.Text = pData(CONST_CREATE_USER)
   
   txtCreateUser.Text = mArray(mGridEX.Grid.row, CONST_CREATE_USER)
   txtCreateDate.Text = UserDateToThai(mArray(mGridEX.Grid.row, CONST_CREATE_DATETIME))
   txtUpdateUser.Text = mArray(mGridEX.Grid.row, CONST_UPDATE_USER)
   txtUpdateDate.Text = UserDateToThai(mArray(mGridEX.Grid.row, CONST_UPDATE_DATETIME))
   
LoadDataCalRent = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCalRent")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCalRent", gErrhandler.LastErrMsg
End Function

Private Function GetCalRent() As Boolean
On Error GoTo ErrHandle
GetCalRent = False
Dim errcode As Long
Dim pMsgDetail As String
   If Not LoadDataCalRent(errcode, pMsgDetail) Then
      If errcode = RET_DATA_NOT_FOUND Then
         If MsgBox(pMsgDetail, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
            cmdCal.Caption = "สรุปข้อมูล"
            cmdCal.Visible = False
            cmdCal.Enabled = False
            cmdListNoWork.Visible = False
            cmdListNoWork.Enabled = False
            GoTo BEFORE_EXIT
         End If
         Call ClearData
         cmdCal.Visible = True
         cmdCal.Enabled = cBoolTag(cmdCal.tag)
         cmdListNoWork.Visible = True
         cmdListNoWork.Enabled = cBoolTag(cmdListNoWork.tag)
      Else
         'Call ClearField
         Call ClearData
      End If
   Else
      Call chkStatus
   End If
         
   
GetCalRent = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCalRent")
   Err.Raise gErrhandler.LastErrNo, "GetCalRent", gErrhandler.LastErrMsg
End Function

Private Sub cmdListNoWork_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS285
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Data Then GoTo BEFORE_EXIT

   If mEC1Array.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Set frm = New frmEMSS285
   Set frm.dataArray = mEC1Array
   frm.ORG_CODE = mskOrg_code.Text
   frm.ORG_ID = mORG_ID
   frm.ORG_NAME = txtOrg_name.Text
   frm.YEAR = txtYear.Text
   frm.month = cboSetMonth.Text
   Load frm
   frm.show vbModal
   
'   Set frm = New frmEMSS285
'   frm.ORG_CODE = mskOrg_code.Text
'   frm.ORG_ID = mORG_ID
'   frm.ORG_NAME = txtOrg_name.Text
'   frm.YEAR = txtYear.Text
'   frm.month = cboSetMonth.Text
'   Load frm
'   frm.show vbModal

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not frm Is Nothing Then Unload frm
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdListNoWork_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS229
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm = New frmEMSS229
   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"
   
   Load frm
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrg_code.Text = Format_Org(sData)
      txtOrg_name.Text = frm.gORG_NAME
      mORG_ID = frm.gORG_ID
   End If
   mLock.UnlockUI
   If mskOrg_code.Enabled Then mskOrg_code.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS244
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS244
   frm.show vbModal
   If Not frm.SelectCancel Then
      mskOrg_code.Text = frm.gCAL_ORG_CODE
      txtOrg_name.Text = frm.gCAL_ORG_NAME
      mORG_ID = frm.gCAL_ORG_ID
      txtYear.Text = frm.gYEAR
      cboSetMonth.Text = frm.gMONTH
      Call GetCalRent
   End If
   mLock.UnlockUI: If mskOrg_code.Enabled Then mskOrg_code.SetFocus
   Unload frm
   Screen.MousePointer = vbDefault
   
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
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdSearch.tag = "SEARCH"
   cmdOrg_id.tag = "SEARCH"
   cmdCal.tag = "CALCULATE"
   cmdCancel_Cal.tag = "CANCEL"
   cmdGetCalRent.tag = "SEARCH"
   cmdDelete.tag = "DELETE"
   
   cmdTmpREqCancel.tag = "REQUEST-CANCEL"
   cmdTmpConfCancel.tag = "CONFIRM-CANCEL"
   cmdTMpUndo.tag = "UNDO"
   cmdTmpConfirm.tag = "CONFIRM"
   
   Call InitForm_Style(Me, True, True, True)
   mskOrg_code.Mask = gConstOrg
   mCheckcal = False
   cmdGetCalRent.Enabled = cBoolTag(cmdGetCalRent.tag)
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Set mEC1Array = New CgrdArray
   
   Call InitGrid
   
   Call AddMonth
   Call chkStatus
   Call ClearData
   
   mskOrg_code.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrg_name.Text = gUser.ORG_NAME
   mORG_ID = gUser.ORG_ID
   
   mShowGrid = True
   ShowGrid (Not mShowGrid)
   
   If mIsCallFromLogin = True Then
      If mCalMonth >= 1 Then cboSetMonth.listindex = mCalMonth - 1
      If mCalYear >= 2500 Then txtYear.Text = mCalYear
   End If
   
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
Private Sub chkStatus()
On Error GoTo ErrHandle
'O:  ร่างสรุปข้อมูล
'D:  ลบร่างสรุปข้อมูล
'C:  ยืนยันการสรุปข้อมูล
'R:  ขอยกเลิกการสรุปข้อมูล
'U:  ยกเลิกการสรุปข้อมูล


'   cmdCal.enabled = cBoolTag(cmdCal.tag)
'   cmdCancel_Cal.enabled = cBoolTag(cmdCancel_Cal.tag)
'   cmdTmp.Visible = True
'   cmdListNoWork.enabled = cBoolTag(cmdListNoWork.tag)
'   cmdDelete.enabled = cBoolTag(cmdDelete.tag)
   
   
   

   cmdCal.Visible = True
   cmdCancel_Cal.Visible = True
   cmdTmp.Visible = True
   cmdDelete.Visible = True
   cmdListNoWork.Visible = True
   
   
   cmdCal.Enabled = cBoolTag(cmdCal.tag)
   cmdCancel_Cal.Enabled = cBoolTag(cmdCancel_Cal.tag)
   cmdListNoWork.Enabled = cBoolTag(cmdListNoWork.tag)
   cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
   
   Call ReArrangeButton
   
   Select Case mStatus
      Case "D":
         lblComputeStatus.Caption = "สถานะ -  ลบร่างสรุปข้อมูล"
         
         cmdCancel_Cal.Enabled = False
         cmdTmp.Enabled = False
         cmdDelete.Enabled = False
         
         cmdCal.Caption = "สรุปข้อมูลใหม่"
      Case "O":
         lblComputeStatus.Caption = "สถานะ - ร่างสรุปข้อมูล"
         
         cmdCal.Enabled = False
         cmdTmp.Enabled = False
         
         cmdCal.Caption = "สรุปข้อมูลใหม่"
         cmdCancel_Cal.Caption = "ยืนยันการสรุปข้อมูล"
         
         cmdCancel_Cal.Enabled = cBoolTag(cmdTmpConfirm.tag)
      Case "C":
         lblComputeStatus.Caption = "สถานะ -  ยืนยันการสรุปข้อมูล"
         
         cmdCal.Enabled = False
         cmdTmp.Enabled = False
         cmdDelete.Enabled = False
         
         cmdCal.Caption = "สรุปข้อมูลใหม่"
         cmdCancel_Cal.Caption = "ขอยกเลิกการสรุปข้อมูล"
         
         cmdCancel_Cal.Enabled = cBoolTag(cmdTmpREqCancel.tag)
      Case "R":
         lblComputeStatus.Caption = "สถานะ - ขอยกเลิกการสรุปข้อมูล"
         
         cmdCal.Enabled = False
         cmdDelete.Enabled = False
         
         cmdCal.Caption = "สรุปข้อมูลใหม่"
         
         If gUser.Org_Center = "Y" Then
            If mORG_ID = gUser.ORG_ID Then
               cmdCancel_Cal.Caption = "Undo ขอยกเลิกการสรุปข้อมูล"
               cmdTmp.Caption = "ยืนยันยกเลิก"
               
               cmdTmp.Enabled = cBoolTag(cmdTmpConfCancel.tag)
               cmdCancel_Cal.Enabled = cBoolTag(cmdTmpConfCancel.tag)
            Else
               cmdCancel_Cal.Caption = "ยืนยันการยกเลิก"
               cmdTmp.Caption = "ยืนยันยกเลิก"
               
               cmdTmp.Enabled = cBoolTag(cmdTmpConfCancel.tag)
               cmdCancel_Cal.Enabled = cBoolTag(cmdTmpConfCancel.tag)
            End If
         Else
            cmdCancel_Cal.Caption = "Undo ยืนยันการยกเลิก"
            cmdTmp.Caption = "ยืนยันยกเลิก"
            
            cmdTmp.Enabled = cBoolTag(cmdTmpConfCancel.tag)
            cmdCancel_Cal.Enabled = cBoolTag(cmdTMpUndo.tag)
         End If
         
         
         
      Case "U":
         lblComputeStatus.Caption = "สถานะ -  ยกเลิกการสรุปข้อมูล "
         
         cmdCancel_Cal.Enabled = False
         cmdTmp.Enabled = False
         cmdDelete.Enabled = False
         
         cmdCal.Caption = "สรุปข้อมูลใหม่"
         
      Case Else:
         lblComputeStatus.Caption = ""
         
         cmdCal.Enabled = False
         cmdCancel_Cal.Enabled = False
         cmdTmp.Enabled = False
         cmdDelete.Enabled = False
         cmdListNoWork.Enabled = False
         
         cmdCal.Visible = False
         cmdDelete.Visible = False
         cmdTmp.Visible = False
         cmdCancel_Cal.Visible = False
         cmdListNoWork.Visible = False
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ReArrangeButton()
On Error GoTo ErrHandle
   
   Dim Flag As Boolean
   
   If gUser.Org_Center = "Y" And mORG_ID = gUser.ORG_ID Then
      Flag = True
   Else
      Flag = False
   End If
   
   'True สำหรับกรณี หน่วยงานส่วนกลางทำการสรุปข้อมูลของส่วนกลางเอง
   'False สำหรับกรณีอื่นๆ
   
   Select Case Flag
      Case True
         cmdTmp.Enabled = True
         cmdTmp.Visible = True
      
         cmdCal.Left = CONST_BUTTON_LEFT_INIT
         cmdCancel_Cal.Left = cmdCal.Left + cmdCal.Width + CONST_BUTTON_GAP
         cmdTmp.Left = cmdCancel_Cal.Left + cmdCancel_Cal.Width + CONST_BUTTON_GAP
         cmdDelete.Left = cmdTmp.Left + cmdTmp.Width + CONST_BUTTON_GAP
         cmdSearch.Left = cmdDelete.Left + cmdDelete.Width + CONST_BUTTON_GAP
         cmdListNoWork.Left = cmdSearch.Left + cmdSearch.Width + CONST_BUTTON_GAP
         
      Case False
         cmdTmp.Enabled = False
         cmdTmp.Visible = False
      
         cmdCal.Left = CONST_BUTTON_LEFT_INIT
         cmdCancel_Cal.Left = cmdCal.Left + cmdCal.Width + CONST_BUTTON_GAP
         cmdDelete.Left = cmdCancel_Cal.Left + cmdCancel_Cal.Width + CONST_BUTTON_GAP
         cmdSearch.Left = cmdDelete.Left + cmdDelete.Width + CONST_BUTTON_GAP
         cmdListNoWork.Left = cmdSearch.Left + cmdSearch.Width + CONST_BUTTON_GAP
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReArrangeButton")
   Err.Raise gErrhandler.LastErrNo, "ReArrangeButton", gErrhandler.LastErrMsg
End Sub

Private Sub AddMonth()
On Error GoTo ErrHandle
Dim i As Integer

   Call InitializeDateData ' เรียกเดือนออกมาแสดง
   With cboSetMonth
      .Clear
      For i = 1 To 12
         .AddItem LongMonthTH(i)
      Next

   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddMonth")
   Err.Raise gErrhandler.LastErrNo, "AddMonth", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   'Set frmEMSS229 = Nothing
   'Set frmEMSS244 = Nothing
   Set frmEMSS205 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


Private Sub grdData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmpRow As Long
   tmpRow = grdData.row
   
   txtCreateUser.Text = mArray(tmpRow, CONST_CREATE_USER)
   txtCreateDate.Text = UserDateToThai(mArray(tmpRow, CONST_CREATE_DATETIME))
   txtUpdateUser.Text = mArray(tmpRow, CONST_UPDATE_USER)
   txtUpdateDate.Text = UserDateToThai(mArray(tmpRow, CONST_UPDATE_DATETIME))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
Dim tmpRow  As Long
   tmpRow = grdData.row
   If tmpRow <> 1 Then GoTo BEFORE_EXIT
   txtCreateUser.Text = mArray(tmpRow, CONST_CREATE_USER)
   txtCreateDate.Text = UserDateToThai(mArray(tmpRow, CONST_CREATE_DATETIME))
   txtUpdateUser.Text = mArray(tmpRow, CONST_UPDATE_USER)
   txtUpdateDate.Text = UserDateToThai(mArray(tmpRow, CONST_UPDATE_DATETIME))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_code_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtOrg_name.Text = ""
   mORG_ID = ""
   Call ClearData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_code_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrg_code)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskOrg_code.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      'New Taweewat 20/10/2004
      If Not CheckKeyDown_Permission(cmdOrg_id.tag, KeyCode) Then GoTo BEFORE_EXIT
      'New Taweewat 05/06/2004
      If Not Validate_Org(mskOrg_code, , Label12.Caption) Then mLock.UnlockUI: If mskOrg_code.Enabled Then mskOrg_code.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrg_code, Label12.Caption, sOrg_name, sOrg_ID) Then mLock.UnlockUI: If mskOrg_code.Enabled Then mskOrg_code.SetFocus: GoTo BEFORE_EXIT
      txtOrg_name.Text = sOrg_name
      mORG_ID = sOrg_ID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_KeyDown")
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
      If TypeOf obj Is ComboBox Then
         obj.Text = ""
         obj.listindex = -1
      End If
      If TypeOf obj Is MaskEdBox Then
         mskOrg_code.Text = gConstOrgFormat
      End If
   Next
   mORG_ID = ""
   mCAL_RENT_ID = ""
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrg_code_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mskOrg_code.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   
   'Call MycmdSearch_Click
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearData
   If Len(Trim$(txtYear.Text)) < 4 Then GoTo BEFORE_EXIT

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Len(Trim$(txtYear.Text)) < 4 Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mCheckcal = True Then GoTo BEFORE_EXIT
   If Len(Trim$(txtYear.Text)) < 4 Then GoTo BEFORE_EXIT
  ' Call MycmdSearch_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




