VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS114 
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
      TabIndex        =   17
      Top             =   -90
      Width           =   11715
      Begin VB.Frame fraSelect 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   2220
         TabIndex        =   27
         Top             =   5220
         Width           =   4815
         Begin VB.OptionButton opt3 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ไม่มี"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   200
            Left            =   3870
            TabIndex        =   28
            Top             =   60
            Width           =   735
         End
         Begin VB.OptionButton opt1 
            BackColor       =   &H00C0FFFF&
            Caption         =   "พ.ร.บ. ขนส่งทางบก"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   200
            Left            =   1770
            TabIndex        =   4
            Top             =   60
            Width           =   1935
         End
         Begin VB.OptionButton opt2 
            BackColor       =   &H00C0FFFF&
            Caption         =   "พ.ร.บ. รถยนต์"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   200
            Left            =   60
            TabIndex        =   3
            Top             =   60
            Width           =   1575
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   60
         TabIndex        =   18
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Index           =   0
            Left            =   600
            TabIndex        =   6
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
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   135
            Width           =   2295
            _ExtentX        =   4048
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
            Left            =   6480
            TabIndex        =   8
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
            Left            =   9540
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   135
            Width           =   1935
            _ExtentX        =   3413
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
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   22
            Top             =   180
            Width           =   555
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
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8580
            TabIndex        =   20
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5760
            TabIndex        =   19
            Top             =   180
            Width           =   735
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3960
         Left            =   225
         TabIndex        =   0
         Top             =   360
         Width           =   11220
         _ExtentX        =   19791
         _ExtentY        =   6985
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
         ColumnsCount    =   4
         Column(1)       =   "frmEMSS114.frx":0000
         Column(2)       =   "frmEMSS114.frx":0148
         Column(3)       =   "frmEMSS114.frx":029C
         Column(4)       =   "frmEMSS114.frx":03CC
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS114.frx":04F0
         FormatStyle(2)  =   "frmEMSS114.frx":05D0
         FormatStyle(3)  =   "frmEMSS114.frx":072C
         FormatStyle(4)  =   "frmEMSS114.frx":07DC
         FormatStyle(5)  =   "frmEMSS114.frx":0890
         FormatStyle(6)  =   "frmEMSS114.frx":0968
         FormatStyle(7)  =   "frmEMSS114.frx":0A20
         ImageCount      =   0
         PrinterProperties=   "frmEMSS114.frx":0A40
      End
      Begin EMS.SmartTextBox txtReg_type_code 
         Height          =   315
         Left            =   2220
         TabIndex        =   1
         Top             =   4515
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtReg_type_name 
         Height          =   315
         Left            =   2220
         TabIndex        =   2
         Top             =   4875
         Width           =   8250
         _ExtentX        =   14552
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
         Left            =   2220
         TabIndex        =   5
         Top             =   5595
         Width           =   8250
         _ExtentX        =   14552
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
         Caption         =   "กลุ่มทะเบียน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1185
         TabIndex        =   26
         Top             =   5265
         Width           =   960
      End
      Begin VB.Label lblReg_type_code 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสทะเบียน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   105
         TabIndex        =   25
         Top             =   4560
         Width           =   2040
      End
      Begin VB.Label lblReg_type_name 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อประเภทการจดทะเบียน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   345
         TabIndex        =   24
         Top             =   4920
         Width           =   1800
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1185
         TabIndex        =   23
         Top             =   5595
         Width           =   960
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   16
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   10
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   11
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   12
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   14
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   15
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   13
      Top             =   7815
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS114"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const REG_GROUP_NONE = "ไม่มี"
Private Const REG_GROUP_CAR = "พ.ร.บ. รถยนต์"
Private Const REG_GROUP_ELSE = "พ.ร.บ. ขนส่งทางบก"

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS114"
Private Const SCREEN_ID = "EMSS114"
Private Const TITLE_NAME = "ข้อมูลรหัสทะเบียน"
Private iMode As Enum_ScrMode
Private CountAct As Long

Private Const CONST_COL_COUNT = 9
Private Const CONST_REG_TYPE_CODE = 0
Private Const CONST_REG_TYPE_NAME = 1
Private Const CONST_REG_GROUP = 2
Private Const CONST_REMARK = 3
Private Const CONST_CREATE_USER = 4
Private Const CONST_CREATE_DATE = 5
Private Const CONST_UPDATE_USER = 6
Private Const CONST_UPDATE_DATE = 7

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private Register_code As String
Private bFromLoad As Boolean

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
   opt3.value = True
   cmdSearch.Visible = False
   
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

   If iMode = Add Or iMode = edit Then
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sRow As String

   sRow = grdData.row
   Screen.MousePointer = vbHourglass
   Call MyDeleteClick
   
'      GoTo BEFORE_EXIT
'   End If
   Me.enabled = True
   Call ClearField
   If Not grdData.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
      mLock.UnlockUI
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)
      cmdAdd.SetFocus
   Else
      grdData.row = sRow
      Call grdData_RowColChange(grdData.row, 1)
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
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

   Screen.MousePointer = vbHourglass
   sData = Trim$(txtReg_type_code.Text)
   If MySaveClick Then
      Call LoadData
      txtReg_type_code.Text = sData
      grdData.row = mCArray.FindPattern(0, txtReg_type_code.Text)
      If iMode <> Add Then
         iMode = Ready
      Else
         Call ClearField
      End If
      Me.enabled = True
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   Else
      'Call LoadData
'      mLock.UnlockUI
'      txtReg_type_code.SetFocus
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS114 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
            If grdData.row = 1 Then
               grdData.RowSelected(0) = True
            End If
         End If
      Case edit
         If Not EditData Then
            GoTo BEFORE_EXIT
         Else
            Call SaveOld
            Call GotoColData(grdData, 1, txtReg_type_code.Text)
            If grdData.row = 1 Then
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

   If Trim$(txtReg_type_code.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblReg_type_code.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtReg_type_code.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtReg_type_code.Text) Or Len(Trim$(txtReg_type_code.Text)) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblReg_type_code.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtReg_type_code.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtReg_type_name.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblReg_type_name.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtReg_type_name.SetFocus
      GoTo BEFORE_EXIT
   End If
   If opt1.value = False And opt2.value = False And opt3.value = False Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, lblGroup.Caption, , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   
   Call InitForm_Style(Me, True, True)
   opt1.BackColor = &HC0FFFF
   opt2.BackColor = &HC0FFFF
   opt3.BackColor = &HC0FFFF
   
   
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
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสทะเบียน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทการจดทะเบียน", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มทะเบียน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 9, jgexAlignLeft)
   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)

   Call mCArray.init(9)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
   mCGridEx.ColumnFormat(CONST_REG_TYPE_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_REG_TYPE_NAME + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_REG_GROUP + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_REMARK + 1) = cfNone

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
'   grdData.Columns(3).Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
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

Private Sub SaveOld()
On Error GoTo ErrHandle

   Register_code = Trim$(txtReg_type_code.Text)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   Err.Raise gErrhandler.LastErrNo, "SaveOld", gErrhandler.LastErrMsg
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
               obj.enabled = True
               
            End If
         Next obj
         txtReg_type_code.enabled = True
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
         Next obj
         opt3.value = True
         If txtReg_type_code.enabled And txtReg_type_code.Visible Then
            mLock.UnlockUI
            txtReg_type_code.SetFocus
         End If
         txtCreateUser(0).enabled = False
         txtCreateDate.enabled = False
         txtUpdateUser.enabled = False
         txtUpdateDate.enabled = False
      Case edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is OptionButton Then
               obj.enabled = True
            End If
         Next obj
         txtReg_type_code.enabled = False
         If txtReg_type_name.enabled And txtReg_type_name.Visible Then
            mLock.UnlockUI
            txtReg_type_name.SetFocus
         End If
         
         txtCreateUser(0).enabled = False
         txtCreateDate.enabled = False
         txtUpdateUser.enabled = False
         txtUpdateDate.enabled = False
      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = True
            End If
            If TypeOf obj Is OptionButton Then
               obj.enabled = False
               'obj.Locked = True
            End If
         Next obj
   End Select
   cmdSearch.Visible = False
   Call Chk_Enable_Cmd
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       If (TypeOf obj Is OptionButton) Then
         obj.value = True
      End If
   Next obj
   'mCGridEx.Refetch
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub StoreOld()
On Error GoTo ErrHandle

   'txtReg_type_code.Text = Register_code
   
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
   grdData.row = mCArray.FindPattern(0, Register_code)
   If grdData.row = 1 Then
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

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sID As String
Dim sData As String
Dim Rowcount As Long
Dim pData() As String
Dim i As Long
   DeleteData = False
   sID = Trim$(mCArray.data(grdData.RowIndex(grdData.row), 0))

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_DelRegisterType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_DELETE_FAIL, , "E1_DelRegisterType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_DelRegisterType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String
   For i = 0 To Rowcount - 1
      pData(CONST_REG_TYPE_CODE) = gSaSc.SASDGetValue(rcode, "REG_TYPE_CODE" & "[" & i & "]")
      pData(CONST_REG_TYPE_NAME) = gSaSc.SASDGetValue(rcode, "REG_TYPE_NAME" & "[" & i & "]")
      Select Case gSaSc.SASDGetValue(rcode, "REG_GROUP" & "[" & i & "]")
      Case "0"
         pData(CONST_REG_GROUP) = REG_GROUP_NONE
      Case "1"
         pData(CONST_REG_GROUP) = REG_GROUP_CAR
      Case "2"
         pData(CONST_REG_GROUP) = REG_GROUP_ELSE
      End Select
      pData(CONST_REMARK) = gSaSc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
      pData(CONST_CREATE_USER) = gSaSc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
      pData(CONST_CREATE_DATE) = gSaSc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]")
      pData(CONST_UPDATE_USER) = gSaSc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
      pData(CONST_UPDATE_DATE) = gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]")
      mCArray.Add pData
   Next i
   mCGridEx.Rebind
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetRegisterType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetRegisterType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetRegisterType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")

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
   
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To Rowcount - 1
      'If gSASc.SASDGetValue(rcode, "REG_TYPE_CODE" & "[" & i & "]") = "88" Or gSASc.SASDGetValue(rcode, "REG_TYPE_CODE" & "[" & i & "]") = "55" Then
         pData(CONST_REG_TYPE_CODE) = gSaSc.SASDGetValue(rcode, "REG_TYPE_CODE" & "[" & i & "]")
         pData(CONST_REG_TYPE_NAME) = gSaSc.SASDGetValue(rcode, "REG_TYPE_NAME" & "[" & i & "]")
         Select Case gSaSc.SASDGetValue(rcode, "REG_GROUP" & "[" & i & "]")
         Case "0"
            pData(CONST_REG_GROUP) = REG_GROUP_NONE
         Case "1"
            pData(CONST_REG_GROUP) = REG_GROUP_CAR
         Case "2"
            pData(CONST_REG_GROUP) = REG_GROUP_ELSE
         End Select
         pData(CONST_REMARK) = gSaSc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
         pData(CONST_CREATE_USER) = gSaSc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
         pData(CONST_CREATE_DATE) = UserDateToThai(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]"))
         pData(CONST_UPDATE_USER) = gSaSc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
         pData(CONST_UPDATE_DATE) = UserDateToThai(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]"))
         mCArray.Add pData
    'End If
   Next i

   mCGridEx.Rebind
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         txtReg_type_code.Text = mCArray(grdData.row, 0)
         txtReg_type_name.Text = mCArray(grdData.row, 1)
         Select Case mCArray(grdData.row, 2)
         Case REG_GROUP_NONE
            opt3.value = True
         Case REG_GROUP_CAR
            opt2.value = True
         Case REG_GROUP_ELSE
            opt1.value = True
         End Select
         txtRemark.Text = mCArray(grdData.row, 3)
         txtCreateUser(0).Text = mCArray(grdData.row, 4)
         txtCreateDate.Text = mCArray(grdData.row, 5)
         txtUpdateUser.Text = mCArray(grdData.row, 6)
         txtUpdateDate.Text = mCArray(grdData.row, 7)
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

Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sCode As String, sSName As String, sGroup As String, sMark As String
Dim user_id As String
Dim sData As String
Dim Rowcount As Long
Dim pData() As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String
Dim i As Long
   AddData = False

   sCode = Trim$(txtReg_type_code.Text)
   sSName = Trim$(txtReg_type_name.Text)
   If opt2.value = True Then
      sGroup = "1"
   ElseIf opt1.value = True Then
      sGroup = "2"
   ElseIf opt3.value = True Then
      sGroup = "0"
   End If
   sMark = Trim$(txtRemark.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_NAME", sSName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_GROUP", sGroup) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_InsRegisterType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_ADD_FAIL, , "E1_InsRegisterType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_InsRegisterType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "REG_TYPE_CODE") > 0 Then
         txtReg_type_code.SetFocus
      End If
      If InStr(pMsg, "REG_TYPE_NAME") > 0 Then
         txtReg_type_name.SetFocus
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
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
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
Dim sMark As String
Dim sID As String
Dim sData As String
Dim Rowcount As Long
Dim pData() As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String
Dim i As Long
   EditData = False
   
   sCode = Trim$(txtReg_type_code.Text)
   sSName = Trim$(txtReg_type_name.Text)
   If opt2.value = True Then
      sGroup = "1"
   ElseIf opt1.value = True Then
      sGroup = "2"
   ElseIf opt3.value = True Then
      sGroup = "0"
   End If
   sMark = Trim$(txtRemark.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_NAME", sSName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_GROUP", sGroup) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_UpdRegisterType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_EDIT_FAIL, , "E1_UpdRegisterType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_UpdRegisterType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "REG_TYPE_CODE") > 0 Then
         txtReg_type_code.SetFocus
      End If
      If InStr(pMsg, "REG_TYPE_NAME") > 0 Then
         txtReg_type_name.SetFocus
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
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Public Sub GotoColData(pGrdData As GridEx, ByVal pCol As Integer, ByVal pData As String)
On Error GoTo ErrHandle
   If pGrdData.ItemCount <= 0 Then
      pGrdData.row = 0
      Exit Sub
   End If
   If Not pGrdData.Find(pCol, jgexEqual, pData) Then
      'new value not found
      'maybe occur where nodata in grid and click cancel
   End If
   DoEvents
   Do While pData <> Trim$(pGrdData.value(pCol))
      If Not pGrdData.Find(pCol, jgexEqual, pData, , pGrdData.row) Then
         Debug.Assert False
         Exit Do
      End If
      DoEvents
   Loop
   pGrdData.EnsureVisible
   pGrdData.Refresh
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GotoColData")
   Err.Raise gErrhandler.LastErrNo, "GotoColData", gErrhandler.LastErrMsg
End Sub

Private Sub Chk_Enable_Cmd()
On Error GoTo ErrHandle
   'grdData.ItemCount = 0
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

Private Sub txtReg_type_code_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtReg_type_code)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReg_type_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReg_type_name_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtReg_type_name)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReg_type_name_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_Click()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRemark)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
