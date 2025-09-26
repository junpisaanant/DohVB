VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS116 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   18
      Top             =   -90
      Width           =   11715
      Begin VB.CheckBox chkActive 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้งาน"
         Height          =   285
         Left            =   2310
         TabIndex        =   6
         Top             =   5760
         Width           =   825
      End
      Begin VB.Frame fraSelect 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   2295
         TabIndex        =   27
         Top             =   4995
         Width           =   4635
         Begin VB.OptionButton opt1 
            BackColor       =   &H00C0FFFF&
            Caption         =   "นอกเงินทุนหมุนเวียน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   2250
            TabIndex        =   4
            Top             =   60
            Width           =   1980
         End
         Begin VB.OptionButton opt2 
            BackColor       =   &H00C0FFFF&
            Caption         =   "งานเงินทุนหมุนเวียน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   120
            TabIndex        =   3
            Top             =   60
            Value           =   -1  'True
            Width           =   2040
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   60
         TabIndex        =   19
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Index           =   0
            Left            =   600
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   32
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Left            =   3300
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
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
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   32
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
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
            TabIndex        =   23
            Top             =   180
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   22
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   21
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   20
            Top             =   180
            Width           =   555
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3735
         Left            =   300
         TabIndex        =   0
         Top             =   360
         Width           =   11160
         _ExtentX        =   19685
         _ExtentY        =   6588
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
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   5
         Column(1)       =   "frmEMSS116.frx":0000
         Column(2)       =   "frmEMSS116.frx":0150
         Column(3)       =   "frmEMSS116.frx":02A4
         Column(4)       =   "frmEMSS116.frx":0410
         Column(5)       =   "frmEMSS116.frx":0534
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS116.frx":067C
         FormatStyle(2)  =   "frmEMSS116.frx":075C
         FormatStyle(3)  =   "frmEMSS116.frx":08B8
         FormatStyle(4)  =   "frmEMSS116.frx":0968
         FormatStyle(5)  =   "frmEMSS116.frx":0A1C
         FormatStyle(6)  =   "frmEMSS116.frx":0AF4
         FormatStyle(7)  =   "frmEMSS116.frx":0BAC
         ImageCount      =   0
         PrinterProperties=   "frmEMSS116.frx":0BCC
      End
      Begin EMS.SmartTextBox txtMoney_type_code 
         Height          =   315
         Left            =   2310
         TabIndex        =   1
         Top             =   4230
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   2
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtMoney_type_name 
         Height          =   315
         Left            =   2310
         TabIndex        =   2
         Top             =   4590
         Width           =   7830
         _ExtentX        =   13811
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   2310
         TabIndex        =   5
         Top             =   5400
         Width           =   7875
         _ExtentX        =   13891
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.Label lblGroup 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1035
         TabIndex        =   29
         Top             =   5040
         Width           =   1185
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1125
         TabIndex        =   28
         Top             =   5760
         Width           =   1095
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1125
         TabIndex        =   26
         Top             =   5445
         Width           =   1095
      End
      Begin VB.Label lblMoney_type_code 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1125
         TabIndex        =   25
         Top             =   4275
         Width           =   1095
      End
      Begin VB.Label lblMoney_type_name 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1125
         TabIndex        =   24
         Top             =   4635
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   17
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   11
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   12
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   13
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   15
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   16
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   14
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS116"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS116"
Private Const SCREEN_ID = "EMSS116"
Private Const TITLE_NAME = "ข้อมูลประเภทเงิน"
Private iMode As Enum_ScrMode
Private CountAct As Long

Private Const CONST_COL_COUNT = 9
Private Const CONST_EQ_MONEY_TYPE_CODE = 0
Private Const CONST_EQ_MONEY_TYPE_NAME = 1
Private Const CONST_BUDGET_EQUIP_TYPE = 2
Private Const CONST_REMARK = 3
Private Const CONST_STATUS = 4
Private Const CONST_CREATE_USER = 5
Private Const CONST_CREATE_DATE = 6
Private Const CONST_UPDATE_USER = 7
Private Const CONST_UPDATE_DATE = 8

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private budget_type As String
Private bFromLoad As Boolean

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmEMSS116 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

   Dim sRow As String

   sRow = grdData.Row
   Call MyDeleteClick
   
'      GoTo BEFORE_EXIT
'   End If
   Me.enabled = True
   Call ClearField
   If Not grdData.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
      mLock.UnlockUI
      cmdAdd.SetFocus
      cmdAdd.SetFocus
   Else
      grdData.Row = sRow
      Call grdData_RowColChange(grdData.Row, 1)
      iMode = Ready
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   cmdSearch.Visible = False

   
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

Private Function MyDeleteClick() As Boolean
On Error GoTo ErrHandle
Dim sDetail As String

   MyDeleteClick = False
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then
      Call LoadData
      GoTo BEFORE_EXIT
   End If
   bFromLoad = True
   Call LoadData
   bFromLoad = False
   MyDeleteClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDeleteClick")
   Err.Raise gErrhandler.LastErrNo, "MyDeleteClick", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   If bFromLoad Then mLock.UnlockUI: cmdAdd.SetFocus: bFromLoad = False
   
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
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   bFromLoad = True
   Call LoadData
   If Not grdData.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
   Else
      iMode = Ready
      bFromLoad = False
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   cmdSearch.Visible = False
   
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทเงิน", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มประเภทเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งาน", 2, jgexAlignCenter)
   m_TotalWidth = 21

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 500)

   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mCGridEX.Rebind

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
'   grdData.Columns(3).Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Add
   Call SaveOld
   
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   Call ClearField
   cmdSearch.Visible = False
   chkActive.value = 1
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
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

   If iMode = Add Or iMode = Edit Then
      Call StoreOld
   End If
   If grdData.ItemCount = 0 Then
      Call ClearField
      iMode = Initial
      mLock.UnlockUI
      cmdAdd.SetFocus
   Else
      iMode = Ready
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   cmdSearch.Visible = False
   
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

Private Sub StoreOld()
On Error GoTo ErrHandle

   'txtMoney_type_code.Text = budget_type
   If grdData.ItemCount <> 0 Then
      Call LoadData
   Else
      Call ClearField
   End If
   If Not grdData.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
      mLock.UnlockUI
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)
      cmdAdd.SetFocus
   Else
      iMode = Ready
   End If
   grdData.Row = mCArray.FindPattern(0, budget_type)
   If grdData.Row = 1 Then
      Call grdData_RowColChange(1, 1)
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "StoreOld")
   Err.Raise gErrhandler.LastErrNo, "StoreOld", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Edit
   Call SaveOld
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   cmdEdit.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   sData = txtMoney_type_code.Text
   Screen.MousePointer = vbHourglass
   If MySaveClick Then
      Call LoadData
      txtMoney_type_code.Text = sData
      grdData.Row = mCArray.FindPattern(0, txtMoney_type_code.Text)
      If iMode <> Add Then
         iMode = Ready
      Else
         Call ClearField
         chkActive.value = 1
      End If
      Me.enabled = True
      
      Call SetButton(iMode)
      Call SetMode(Me, iMode)
      cmdSearch.Visible = False
   Else
      'Call LoadData
   End If
   Screen.MousePointer = vbDefault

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

Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle

   MySaveClick = False
   If Not ValidateData Then GoTo BEFORE_EXIT
   Select Case iMode
      Case Add
         If Not AddData Then
            GoTo BEFORE_EXIT
         Else
            Call SaveOld
            If grdData.Row = 1 Then
               grdData.RowSelected(0) = True
            End If
         End If
      Case Edit
         If Not EditData Then
            GoTo BEFORE_EXIT
         Else
            Call SaveOld
            If grdData.Row = 1 Then
               grdData.RowSelected(0) = True
            End If
         End If
   End Select
   MySaveClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   If Trim$(txtMoney_type_code.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMoney_type_code.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMoney_type_code.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtMoney_type_code.Text)) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblMoney_type_code.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMoney_type_code.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtMoney_type_name.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMoney_type_name.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMoney_type_name.SetFocus
      GoTo BEFORE_EXIT
   End If
   If opt1.value = False And opt2.value = False Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim i As Long
   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstEquipMoneyType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_LstEquipMoneyType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E1_LstEquipMoneyType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")

   If pCode <> 0 Then
      If pCode = RET_DATA_NOT_FOUND Then
         If bFromLoad = True Then GoTo BEFORE_EXIT
         gDetail = pMsg
         MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         gDetail = pMsg
         MsgBox GetMsg(Load_Data_Fail), vbExclamation
      End If
      GoTo BEFORE_EXIT
   End If
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
   
      'If gSASc.SASDGetValue(rcode, "EQ_MONEY_TYPE_CODE" & "[" & i & "]") = "AA" Then
      pData(CONST_EQ_MONEY_TYPE_CODE) = gSASc.SASDGetValue(rcode, "EQ_MONEY_TYPE_CODE" & "[" & i & "]")
      pData(CONST_EQ_MONEY_TYPE_NAME) = gSASc.SASDGetValue(rcode, "EQ_MONEY_TYPE_NAME" & "[" & i & "]")
      pData(CONST_BUDGET_EQUIP_TYPE) = gSASc.SASDGetValue(rcode, "BUDGET_EQUIP_TYPE" & "[" & i & "]")
      Select Case gSASc.SASDGetValue(rcode, "BUDGET_EQUIP_TYPE" & "[" & i & "]")
         Case gBudgetEquipType.NonGov_Code   'F
            pData(CONST_BUDGET_EQUIP_TYPE) = gBudgetEquipType.NonGov_Desc ' "งานเงินทุนหมุนเวียน"
         Case gBudgetEquipType.Gov_Code   'B
            pData(CONST_BUDGET_EQUIP_TYPE) = gBudgetEquipType.Gov_Desc ' "นอกเงินทุนหมุนเวียน"
      End Select
      
      pData(CONST_REMARK) = gSASc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
      Select Case gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
      Case gSTATUS_OK
         pData(CONST_STATUS) = gOK
      Case gSTATUS_CANCEL
         pData(CONST_STATUS) = gCANCEL
      End Select
      pData(CONST_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
      pData(CONST_CREATE_DATE) = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]"))
      pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
      pData(CONST_UPDATE_DATE) = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]"))
      mCArray.Add pData
      'End If
   Next i

   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         txtMoney_type_code.Text = mCArray(grdData.Row, 0)
         txtMoney_type_name.Text = mCArray(grdData.Row, 1)
         Select Case mCArray(grdData.Row, 2)
         Case gBudgetEquipType.NonGov_Desc 'งานเงินทุนหมุนเวียน
            opt2.value = True
         Case gBudgetEquipType.Gov_Desc 'นอกเงินทุนหมุนเวียน
            opt1.value = True
         End Select
         txtRemark.Text = mCArray(grdData.Row, 3)
         Select Case mCArray(grdData.Row, 4)
         Case gOK
            chkActive.value = 1
         Case gCANCEL
            chkActive.value = 0
         End Select
         txtCreateUser(0).Text = mCArray(grdData.Row, 5)
         txtCreateDate.Text = mCArray(grdData.Row, 6)
         txtUpdateUser.Text = mCArray(grdData.Row, 7)
         txtUpdateDate.Text = mCArray(grdData.Row, 8)
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = True
            End If
            If TypeOf obj Is OptionButton Then
               obj.enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = False

            End If
         Next obj
         
      Case Add
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is OptionButton Then
               obj.enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = True
            End If
         Next obj
         If txtMoney_type_code.enabled And txtMoney_type_code.Visible Then
            mLock.UnlockUI
            txtMoney_type_code.SetFocus
         End If
         
      Case Edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is OptionButton Then
               obj.enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = True
            End If
         Next obj
         txtMoney_type_code.enabled = False
         
         If txtMoney_type_name.enabled And txtMoney_type_name.Visible Then
            mLock.UnlockUI
            txtMoney_type_name.SetFocus
         End If
      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = True
            End If
            If TypeOf obj Is OptionButton Then
               obj.enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = False
            End If
         Next obj
   End Select
         Call Chk_Enable_Cmd
         txtCreateUser(0).Locked = True
         txtCreateDate.Locked = True
         txtUpdateUser.Locked = True
         txtUpdateDate.Locked = True
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub SaveOld()
On Error GoTo ErrHandle

   budget_type = Trim$(txtMoney_type_code.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   Err.Raise gErrhandler.LastErrNo, "SaveOld", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       If (TypeOf obj Is CheckBox) Then
           obj.value = 0
       End If
       If (TypeOf obj Is OptionButton) Then
           obj.value = 0
       End If
   Next obj
   'mCGridEx.Refetch
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sID As String
Dim sData As String
Dim RowCount As Long
Dim pData() As String
Dim i As Long
   DeleteData = False
   sID = Trim$(mCArray.Data(grdData.RowIndex(grdData.Row), 0))

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_MONEY_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_DelEquipMoneyType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_DELETE_FAIL, , "E1_DelEquipMoneyType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E1_DelEquipMoneyType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
   mCArray.Clear
   
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sCode As String
Dim sSName As String
Dim sGroup As String
Dim sStatus As String
Dim sMark As String
Dim sData As String
Dim RowCount As Long
Dim pData() As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String
Dim i As Long

   AddData = False

   sCode = Trim$(txtMoney_type_code.Text)
   sSName = Trim$(txtMoney_type_name.Text)
   If opt2.value = True Then
      sGroup = gBudgetEquipType.NonGov_Code
   ElseIf opt1.value = True Then
      sGroup = gBudgetEquipType.Gov_Code
   End If
   
   If chkActive.value = 0 Then
      sStatus = gSTATUS_CANCEL
   Else
      sStatus = gSTATUS_OK
   End If
   sMark = Trim$(txtRemark.Text)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_MONEY_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_MONEY_TYPE_NAME", sSName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", sGroup) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT

   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_InsEquipMoneyType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_ADD_FAIL, , "E1_InsEquipMoneyType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E1_InsEquipMoneyType", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Add_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "EQ_MONEY_TYPE_CODE") > 0 Then
         txtMoney_type_code.SetFocus
      End If
      If InStr(pMsg, "EQ_MONEY_TYPE_NAME") > 0 Then
         txtMoney_type_name.SetFocus
      End If
   End If
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Add_Data_Fail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
   mCArray.Clear
   
   AddData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sCode As String
Dim sSName As String
Dim sGroup As String
Dim sStatus As String
Dim sMark As String
Dim sID As String
Dim sData As String
Dim RowCount As Long
Dim pData() As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String
Dim i As Long
   EditData = False
   
   sCode = Trim$(txtMoney_type_code.Text)
   sSName = Trim$(txtMoney_type_name.Text)
   If opt2.value = True Then
      sGroup = gBudgetEquipType.NonGov_Code
   ElseIf opt1.value = True Then
      sGroup = gBudgetEquipType.Gov_Code
   End If
   
   If chkActive.value = 0 Then
      sStatus = gSTATUS_CANCEL
   Else
      sStatus = gSTATUS_OK
   End If
   sMark = Trim$(txtRemark.Text)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_MONEY_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_MONEY_TYPE_NAME", sSName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", sGroup) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_UpdEquipMoneyType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_EDIT_FAIL, , "E1_UpdEquipMoneyType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E1_UpdEquipMoneyType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "EQ_MONEY_TYPE_CODE") > 0 Then
         txtMoney_type_code.SetFocus
      End If
      If InStr(pMsg, "EQ_MONEY_TYPE_NAME") > 0 Then
         txtMoney_type_name.SetFocus
      End If
   End If
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(edit_Data_Fail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   mCArray.Clear
   
   EditData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Sub Chk_Enable_Cmd()
On Error GoTo ErrHandle

   If grdData.ItemCount > 0 Then
      cmdEdit.enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.enabled = cBoolTag(cmdDelete.tag)
   Else
      cmdEdit.enabled = False
      cmdDelete.enabled = False
      cmdEdit.Visible = False
      cmdDelete.Visible = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd", gErrhandler.LastErrMsg
End Sub

Private Sub txtMoney_type_code_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMoney_type_code)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMoney_type_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMoney_type_name_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMoney_type_name)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMoney_type_name_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRemark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
