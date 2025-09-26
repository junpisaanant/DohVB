VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS514 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7260
   ScaleWidth      =   11940
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdTmpSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   1410
      TabIndex        =   30
      Top             =   6645
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   6
      Top             =   6645
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6600
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   11715
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   2715
         Style           =   2  'Dropdown List
         TabIndex        =   32
         Top             =   210
         Width           =   4395
      End
      Begin VB.CheckBox ChkAll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกทั้งหมด"
         Height          =   240
         Left            =   240
         TabIndex        =   31
         Top             =   720
         Width           =   1185
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3555
         Left            =   195
         TabIndex        =   2
         Top             =   1065
         Width           =   11265
         _ExtentX        =   19870
         _ExtentY        =   6271
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS514.frx":0000
         FormatStyle(2)  =   "frmACCS514.frx":015C
         FormatStyle(3)  =   "frmACCS514.frx":020C
         FormatStyle(4)  =   "frmACCS514.frx":02C0
         FormatStyle(5)  =   "frmACCS514.frx":0398
         FormatStyle(6)  =   "frmACCS514.frx":0450
         FormatStyle(7)  =   "frmACCS514.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS514.frx":0550
      End
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Height          =   1425
         Left            =   210
         TabIndex        =   15
         Top             =   4605
         Width           =   11265
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   960
            TabIndex        =   5
            Top             =   960
            Width           =   10140
            _ExtentX        =   17886
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            MultiLine       =   -1  'True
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
            Left            =   1725
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   180
            Width           =   3585
            _ExtentX        =   6324
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtOrgCode 
            Height          =   315
            Left            =   960
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   180
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtCloseDate 
            Height          =   315
            Left            =   6720
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   210
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.ComboSelect cboRecordName 
            Height          =   315
            Left            =   960
            TabIndex        =   3
            Top             =   570
            Width           =   4380
            _ExtentX        =   7726
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtRecordPos 
            Height          =   315
            Left            =   6720
            TabIndex        =   4
            Top             =   570
            Width           =   4380
            _ExtentX        =   7726
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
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
         Begin VB.Label lblRecordPos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่งผู้ปิดบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5400
            TabIndex        =   28
            Top             =   630
            Width           =   1260
         End
         Begin VB.Label lblDivision 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   195
            TabIndex        =   25
            Top             =   240
            Width           =   690
         End
         Begin VB.Label lblDetail 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียด"
            Height          =   195
            Left            =   75
            TabIndex        =   18
            Top             =   1020
            Width           =   870
         End
         Begin VB.Label lblUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ปิดบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   225
            TabIndex        =   17
            Top             =   630
            Width           =   660
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ปิดบัญชี"
            Height          =   195
            Left            =   5790
            TabIndex        =   16
            Top             =   270
            Width           =   870
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   390
         Left            =   120
         TabIndex        =   10
         Top             =   6050
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   60
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6360
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   45
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   45
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   585
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   45
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   14
            Top             =   45
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   13
            Top             =   60
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   12
            Top             =   90
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   11
            Top             =   90
            Width           =   435
         End
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1290
         TabIndex        =   0
         Top             =   210
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   9999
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
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2130
         TabIndex        =   33
         Top             =   270
         Width           =   465
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   315
         TabIndex        =   26
         Top             =   270
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10365
      TabIndex        =   7
      Top             =   6645
      Width           =   1335
   End
   Begin VB.CommandButton cmdAccountClose 
      Caption         =   "ปิดบัญชี"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   6645
      Width           =   1320
   End
   Begin VB.CommandButton cmdCancelClose 
      Caption         =   "ยกเลิกปิดบัญชี"
      Height          =   375
      Left            =   0
      TabIndex        =   29
      Top             =   6645
      Width           =   1320
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10365
      TabIndex        =   8
      Top             =   6645
      Width           =   1320
   End
End
Attribute VB_Name = "frmACCS514"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "การบันทึกปิดบัญชีสิ้นปีงบประมาณ"
Private Const SCREEN_ID As String = "ACCS514"
Private Const MODULE_NAME As String = "frmACCS514"
Private iMode As Enum_ScrMode
Private mLock As clsLockUI
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private CurrentRow As Long
Private bFromLoad As Boolean
Private sServiceOption As String
Private mFlag As String
Private Enum col
   CHK = 0
   ORG_FULLCODE
   ORG_NAME
   STATUS_NAME
   EXAMINE_STATUS_NAME
   Status
   EXAMINE_STATUS
   CLOSE_FLAG
   ORG_ID
   CREATE_USER
   CREATE_DATETIME
   UPDATE_USER
   UPDATE_DATETIME
   CLOSE_DATE
   RECORDER_NAME
   RECORDER_POS
   Remark
   month
   count
End Enum

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim cls As clsPipeData
Dim i As Long
Dim closeFlag As String
Dim ORG_CODE As String
Dim pData() As String
   
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   
   Select Case cboStatus.listindex
      Case 0: closeFlag = "W"
      Case 1: closeFlag = "C"
      Case 2: closeFlag = "N"
      Case 3: closeFlag = "A"
      Case Else: closeFlag = ""
   End Select
   
   If Len(Trim$(txtBudgetYear.Text)) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_FLAG", closeFlag) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSaSc, "A5_LstTrialBalanceYY", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
 
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, col.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(col.ORG_ID, "ORG_ID")
   Call cls.SetValue(col.ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(col.ORG_NAME, "ORG_NAME")
   Call cls.SetValue(col.Status, "STATUS")
   Call cls.SetValue(col.EXAMINE_STATUS, "EXAMINE_STATUS")
   Call cls.SetValue(col.CREATE_USER, "CREATE_USER")
   Call cls.SetValue(col.CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(col.UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(col.UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(col.month, "MONTH")
   Call cls.SetValue(col.CLOSE_FLAG, "CLOSE_FLAG")
   Call cls.SetValue(col.RECORDER_NAME, "RECORDER_NAME")
   Call cls.SetValue(col.RECORDER_POS, "RECORDER_POS")
   Call cls.SetValue(col.Remark, "REMARK")

   For i = 0 To RowCount - 1
      ReDim pData(col.count) As String
      
      pData(col.ORG_ID) = cls.GetValue(col.ORG_ID)
      pData(col.ORG_FULLCODE) = Format_Org(cls.GetValue(col.ORG_FULLCODE))
      pData(col.ORG_NAME) = cls.GetValue(col.ORG_NAME)
      pData(col.Status) = cls.GetValue(col.Status)
      pData(col.EXAMINE_STATUS) = cls.GetValue(col.EXAMINE_STATUS)
      pData(col.CREATE_USER) = cls.GetValue(col.CREATE_USER)
      pData(col.CREATE_DATETIME) = cls.GetValue(col.CREATE_DATETIME)
      pData(col.UPDATE_USER) = cls.GetValue(col.UPDATE_USER)
      pData(col.UPDATE_DATETIME) = cls.GetValue(col.UPDATE_DATETIME)
      pData(col.CLOSE_DATE) = ThaiDate(Mid(pData(col.UPDATE_DATETIME), 1, 10))
      pData(col.month) = cls.GetValue(col.month)
      pData(col.RECORDER_NAME) = cls.GetValue(col.RECORDER_NAME)
      pData(col.RECORDER_POS) = cls.GetValue(col.RECORDER_POS)
      pData(col.Remark) = cls.GetValue(col.Remark)
      ORG_CODE = pData(col.ORG_FULLCODE)
      closeFlag = cls.GetValue(col.CLOSE_FLAG)
      pData(col.CLOSE_FLAG) = closeFlag
      If closeFlag = "C" Then
         pData(col.STATUS_NAME) = "ปิดบัญชีสิ้นปีแล้ว"
      ElseIf closeFlag = "W" Then
         pData(col.STATUS_NAME) = "รอปิดบัญชีสิ้นปี"
      ElseIf closeFlag = "N" Then
         pData(col.STATUS_NAME) = "ยังปิดบัญชีไม่ครบทุกเดือน"
      ElseIf closeFlag = "A" Then
         pData(col.STATUS_NAME) = "ปิดบัญชีสิ้นเดือนเรียบร้อย"
      End If
      
      If (pData(col.month) <> "09" Or pData(col.EXAMINE_STATUS) <> "S") And closeFlag = "A" Then
         pData(col.EXAMINE_STATUS_NAME) = "รอส่วนกลางตรวจสอบ"
      Else
         pData(col.EXAMINE_STATUS_NAME) = ""
      End If
            
      mCArray.Add pData
   Next i
   LoadData = True
   
BEFORE_EXIT:
   If LoadData = False Then
      SetButton (Initial)
   End If
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
Dim fmtCon As JSFmtCondition
Dim fmtCon2 As JSFmtCondition
Dim fmtCon3 As JSFmtCondition

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงาน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงาน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะการปิดบัญชี", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะการตรวจสอบ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "STATUS", 3, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXAMINE_STATUS", 3, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CLOSE_FLAG", 3, jgexAlignLeft, , , False)
      
   m_TotalWidth = 23
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 30)
   grdData.Columns(1).Width = 390
   grdData.Columns(2).Width = 1700
   grdData.Columns(3).Width = 4000
   grdData.Columns(4).Width = 2315
   grdData.Columns(5).Width = 2200
   Call mCArray.Init(5)
   Call mCArray.Init(col.count)
   
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

   Set fmtCon = grdData.FmtConditions.Add(col.CLOSE_FLAG + 1, jgexEqual, "C")
   fmtCon.FormatStyle.ForeColor = &HC00000
   fmtCon.FormatStyle.BackColor = &HC0FFFF

   Set fmtCon2 = grdData.FmtConditions.Add(col.CLOSE_FLAG + 1, jgexEqual, "N")
   fmtCon2.FormatStyle.ForeColor = &HFF&
   
   Set fmtCon3 = grdData.FmtConditions.Add(col.CLOSE_FLAG + 1, jgexEqual, "A")
   fmtCon3.FormatStyle.ForeColor = &H8000&

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub cboRecordName_Change()
On Error GoTo ErrHandle
   txtRecordPos.Text = cboRecordName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecordName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecordName_Click()
On Error GoTo ErrHandle
   txtRecordPos.Text = cboRecordName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecordName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearData
   If Trim$(txtBudgetYear.Text) <> "" Then Call GetData
     
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearData
   If Trim$(txtBudgetYear.Text) <> "" Then Call GetData
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ChkAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim val As String
   Dim tmpRow As Long
   Dim i As Long
   tmpRow = grdData.row
   val = ChkAll.value
   For i = 1 To mCArray.ItemCount
      mCArray(i, col.CHK) = ChkAll.value
   Next i
   mCGridEX.Rebind
   ChkAll.value = val

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ChkAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAccountClose_Click()
On Error GoTo ErrHandle
   
   If Not ValidateDataGrd Then GoTo BEFORE_EXIT
   Call SetButton(Add)
   txtCloseDate.Text = ThaiDate(gCurrentDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccountClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   Call SetButton(Ready)
'   Call ClearData(, False)
'   Call FocusGrid
   Call ClearData
   Call GetData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ต้องการ " & cmdCancelClose.Caption & " หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION, , , True) <> vbYes Then
        GoTo BEFORE_EXIT
   End If
   If Not ValidateDataGrd Then GoTo BEFORE_EXIT
   If Not CancelClose Then GoTo BEFORE_EXIT
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not InsertData Then GoTo BEFORE_EXIT
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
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
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdCancelClose.tag = "CANCEL"
   cmdAccountClose.tag = "ADD"
   cmdTmpSearch.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SetButton(Initial)
   bFromLoad = True

   
   cboRecordName.Clone = gCboOfficer
   cboRecordName.LockLevel = cbsOffice

   cboStatus.AddItem ("รอปิดบัญชีสิ้นปี")
   cboStatus.AddItem ("ปิดบัญชีสิ้นปีแล้ว")
   cboStatus.AddItem ("ยังปิดบัญชีไม่ครบทุกเดือน")
   cboStatus.AddItem ("ปิดบัญชีสิ้นเดือนเรียบร้อย แต่ส่วนกลางยังไม่ตรวจสอบ")
   cboStatus.listindex = 0
   
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS514s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS514s
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal


BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccount_Click")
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

Private Sub EnabledDetail(val As Boolean)
On Error GoTo ErrHandle
   cboRecordName.Locked = Not val
   txtRecordPos.Locked = Not val
   txtRemark.Locked = Not val
   grdData.Enabled = val
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledDetail")
   Err.Raise gErrhandler.LastErrNo, "EnabledDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(mode As Enum_ScrMode)
On Error GoTo ErrHandle
   iMode = mode
'   cmdAccountClose.enabled = False
'   cmdAccountClose.Visible = False
   Select Case mode
      Case Initial
         Call EnabledDetail(False)
         txtBudgetYear.Locked = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         cmdCancelClose.Visible = False
         cmdAccountClose.Visible = False
         ChkAll.Enabled = False
      Case Add, edit
         Call EnabledDetail(True)
         txtBudgetYear.Locked = True
         grdData.Enabled = False
          grdData.AllowEdit = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         cmdAccountClose.Enabled = False
         cmdCancelClose.Enabled = False
         If mode = Add Then
            
            cmdAccountClose.Enabled = False
            cmdAccountClose.Visible = True
            cmdCancelClose.Visible = False
            ChkAll.Enabled = False
         Else
            cmdAccountClose.Visible = False
            cmdCancelClose.Visible = True
            cmdCancelClose.Enabled = False
            ChkAll.Enabled = False
         End If
      Case Ready
         Call EnabledDetail(False)
         txtBudgetYear.Locked = False
         grdData.Enabled = True
         grdData.AllowEdit = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         cmdAccountClose.Enabled = cBoolTag(cmdAccountClose.tag)
         cmdAccountClose.Visible = True
         ChkAll.Enabled = True
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub


Private Sub ClearData(Optional bClearYear As Boolean = False, Optional bClearGrid As Boolean = True)
On Error GoTo ErrHandle
Dim ctrl As control
   
   For Each ctrl In Me
      If ctrl.name = txtBudgetYear.name Then
         If bClearYear Then Call ClearControlData(ctrl)
      Else
         If ctrl.name <> cboStatus.name Then
            Call ClearControlData(ctrl)
         End If
      End If
   Next ctrl
   
   If mCArray.ItemCount > 0 And bClearGrid Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   
   Call ClearData
   Call SetButton(Initial)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdTmpSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ChkStatus()
On Error GoTo ErrHandle
      
   If Trim$(cboStatus.Text) = "รอปิดบัญชีสิ้นปี" And mCArray.ItemCount > 0 Then
        cmdAccountClose.Visible = True
        cmdAccountClose.Enabled = cBoolTag(cmdAccountClose.tag)
        cmdCancelClose.Visible = False
        ChkAll.Enabled = True
        grdData.AllowEdit = True
   
   ElseIf Trim$(cboStatus.Text) = "ปิดบัญชีสิ้นปีแล้ว" And mCArray.ItemCount > 0 Then
        cmdAccountClose.Visible = False
        cmdCancelClose.Visible = True
        cmdCancelClose.Enabled = cBoolTag(cmdCancelClose.tag)
        ChkAll.Enabled = True
        grdData.AllowEdit = True
   Else
      cmdAccountClose.Visible = False
      cmdCancelClose.Visible = False
      ChkAll.Enabled = False
      grdData.AllowEdit = False
   End If
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   Err.Raise gErrhandler.LastErrNo, "ChkStatus", gErrhandler.LastErrMsg
End Sub

Private Sub GetData()
On Error GoTo ErrHandle
Dim row As Long
   
   row = grdData.row
   
   Call ClearData
   If Not LoadData Then GoTo BEFORE_EXIT
   
   If mCArray.ItemCount > 0 Then
      If iMode = Add Then row = mCArray.ItemCount
      Call SetButton(Ready)
      grdData.row = row
      Call FocusGrid
   Else
      Call SetButton(Initial)
   End If
  
  Call ChkStatus
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub

Private Sub FocusGrid()
On Error GoTo ErrHandle
   Dim row As Long
   Dim closeFlag As String
   row = grdData.row
   
   If row < 1 Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   closeFlag = mCArray(row, col.CLOSE_FLAG)
   
   txtOrgCode.Text = mCArray(row, col.ORG_FULLCODE)
   txtOrgName.Text = mCArray(row, col.ORG_NAME)
   txtCloseDate.Text = mCArray(row, col.CLOSE_DATE)
   cboRecordName.Text = mCArray(row, col.RECORDER_NAME)
   txtRecordPos.Text = mCArray(row, col.RECORDER_POS)
   txtRemark.Text = mCArray(row, col.Remark)
   
   txtCreateDate.Text = UserDate(mCArray(row, col.CREATE_DATETIME))
   txtUpdateDate.Text = UserDate(mCArray(row, col.UPDATE_DATETIME))
   txtCreateUser.Text = mCArray(row, col.CREATE_USER)
   txtUpdateUser.Text = mCArray(row, col.UPDATE_USER)
   
   If closeFlag = "C" Then
         cmdAccountClose.Visible = False
         cmdCancelClose.Visible = True
         cmdCancelClose.Enabled = cBoolTag(cmdCancelClose.tag)
   ElseIf closeFlag = "W" Then
         cmdAccountClose.Visible = True
         cmdAccountClose.Enabled = cBoolTag(cmdAccountClose.tag)
         cmdCancelClose.Visible = False
   Else
         cmdAccountClose.Visible = False
         cmdAccountClose.Enabled = False
         cmdCancelClose.Visible = False
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer

   
   If Trim$(cboRecordName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblUser.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboRecordName.Enabled Then cboRecordName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRecordPos.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRecordPos.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRecordPos.Enabled Then txtRecordPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call cls.AddCombo(cboRecordName)
   
   If Not cls.Validate Then
      mLock.UnlockUI: If cboRecordName.Enabled Then cboRecordName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDataGrd() As Boolean
On Error GoTo ErrHandle
   ValidateDataGrd = False
   Dim i As Long
   Dim bValidateCHK As Boolean
   
   bValidateCHK = False
   
   For i = 1 To mCArray.ItemCount
      If mCArray(i, col.CHK) = "-1" Or mCArray(i, col.CHK) = "1" Then
         bValidateCHK = True
      End If
    Next i
    
   If Not bValidateCHK Then
      Call GetResMsg(0, "กรุณาเลือกรายการอย่างน้อย 1 รายการ", , vbInformation, MSG_TITLE_INFORMATION)
      mLock.UnlockUI
      If cmdAccountClose.Enabled And cmdAccountClose.Visible Then cmdAccountClose.SetFocus
      GoTo BEFORE_EXIT
      If cmdCancelClose.Enabled And cmdCancelClose.Visible Then cmdCancelClose.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateDataGrd = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function CancelClose() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim iPointerArr As Long
Dim iREC_CNT As Integer

   pSASD = gSaSc.SASDAlloc
   CancelClose = False
   sServiceOption = "2"
   iPointerArr = 0
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
   For i = 0 To mCArray.ItemCount - 1
       If (mCArray(i + 1, col.CHK) = "-1" Or mCArray(i + 1, col.CHK) = "1") Then
          If Not SASDAddVar_Array(gSaSc, pSASD, "CLOSE_ORG_ID", mCArray(i + 1, col.ORG_ID), iPointerArr) Then GoTo BEFORE_EXIT
          iREC_CNT = iREC_CNT + 1
          iPointerArr = iPointerArr + 1
      End If
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "REC_CNT", iREC_CNT) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_InsTrialBalanceYY", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Call GetResMsg(0, GetMsg(COMPLETE, cmdCancelClose.Caption), , vbInformation, MSG_TITLE_INFORMATION)

CancelClose = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelClose")
   Err.Raise gErrhandler.LastErrNo, "CancelClose", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim iPointerArr As Long
Dim iREC_CNT As Integer

InsertData = False
iREC_CNT = 0
   pSASD = gSaSc.SASDAlloc
    
   sServiceOption = "1"
    iPointerArr = 0
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   For i = 0 To mCArray.ItemCount - 1
       If (mCArray(i + 1, col.CHK) = "-1" Or mCArray(i + 1, col.CHK) = "1") Then
          If Not SASDAddVar_Array(gSaSc, pSASD, "CLOSE_ORG_ID", mCArray(i + 1, col.ORG_ID), iPointerArr) Then GoTo BEFORE_EXIT
          iREC_CNT = iREC_CNT + 1
          iPointerArr = iPointerArr + 1
      End If
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "REC_CNT", iREC_CNT) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_InsTrialBalanceYY", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Call GetResMsg(0, GetMsg(COMPLETE, cmdAccountClose.Caption), , vbInformation, MSG_TITLE_INFORMATION)

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim row As String
   Dim docOrgId As String
   AddVar = False
          
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_NAME", Trim$(cboRecordName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_POS", Trim$(txtRecordPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

 AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

