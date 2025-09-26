VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS502 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11985
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7500
   ScaleWidth      =   11985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdTmpSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   2490
      TabIndex        =   33
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10140
      TabIndex        =   14
      Top             =   6700
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6700
      Left            =   0
      TabIndex        =   15
      Top             =   0
      Width           =   11715
      Begin GridEX20.GridEX grdData 
         Height          =   3105
         Left            =   225
         TabIndex        =   1
         Top             =   720
         Width           =   11205
         _ExtentX        =   19764
         _ExtentY        =   5477
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         ColumnAutoResize=   -1  'True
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
         FormatStyle(1)  =   "frmACCS502.frx":0000
         FormatStyle(2)  =   "frmACCS502.frx":015C
         FormatStyle(3)  =   "frmACCS502.frx":020C
         FormatStyle(4)  =   "frmACCS502.frx":02C0
         FormatStyle(5)  =   "frmACCS502.frx":0398
         FormatStyle(6)  =   "frmACCS502.frx":0450
         FormatStyle(7)  =   "frmACCS502.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS502.frx":0550
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   22
         Top             =   6150
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9440
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   120
            Width           =   1880
            _ExtentX        =   3307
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
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   120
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
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   120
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
            Left            =   600
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   120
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   60
            TabIndex        =   30
            Top             =   120
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   29
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8480
            TabIndex        =   28
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   27
            Top             =   120
            Width           =   675
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   2300
         Left            =   225
         TabIndex        =   16
         Top             =   3840
         Width           =   11205
         Begin VB.CommandButton cmdAdd 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   9240
            TabIndex        =   9
            Top             =   270
            Width           =   1695
         End
         Begin EMS.SmartTextBox txtNickName 
            Height          =   315
            Left            =   1980
            TabIndex        =   5
            Top             =   1410
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   1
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
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   1980
            TabIndex        =   3
            Top             =   675
            Width           =   6975
            _ExtentX        =   12303
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtCode 
            Height          =   315
            Left            =   1980
            TabIndex        =   2
            Top             =   300
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   3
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
         Begin VB.CheckBox ChkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   1980
            TabIndex        =   6
            Top             =   1780
            Value           =   1  'Checked
            Width           =   855
         End
         Begin VB.ComboBox cboGroup 
            Appearance      =   0  'Flat
            Height          =   315
            ItemData        =   "frmACCS502.frx":0728
            Left            =   1980
            List            =   "frmACCS502.frx":072A
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   1035
            Width           =   2175
         End
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   9240
            TabIndex        =   10
            Top             =   690
            Width           =   1695
         End
         Begin VB.CommandButton cmdItemAccount 
            Caption         =   "ข้อมูลรหัสบัญชีย่อย"
            Height          =   375
            Left            =   9240
            TabIndex        =   12
            Top             =   1530
            Width           =   1695
         End
         Begin VB.CommandButton cmdSave 
            Caption         =   "บันทึกรายการ"
            Height          =   375
            Left            =   9240
            TabIndex        =   7
            Top             =   1110
            Width           =   1695
         End
         Begin VB.CommandButton cmdDelete 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   9240
            TabIndex        =   11
            Top             =   1110
            Width           =   1695
         End
         Begin VB.CommandButton cmdCancel 
            Caption         =   "ยกเลิกรายการ"
            Height          =   375
            Left            =   9240
            TabIndex        =   8
            Top             =   1530
            Width           =   1695
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   1410
            TabIndex        =   21
            Top             =   1785
            Width           =   465
         End
         Begin VB.Label lblNickName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มรหัสบัญชีย่อย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   645
            TabIndex        =   20
            Top             =   1410
            Width           =   1230
         End
         Begin VB.Label lblGroup 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมวดบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1125
            TabIndex        =   19
            Top             =   1035
            Width           =   750
         End
         Begin VB.Label lblName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อประเภทบัญชีหลัก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   480
            TabIndex        =   18
            Top             =   675
            Width           =   1395
         End
         Begin VB.Label lblCode 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสประเภทบัญชีหลัก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   390
            TabIndex        =   17
            Top             =   300
            Width           =   1485
         End
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1170
         TabIndex        =   0
         Top             =   360
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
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
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   255
         TabIndex        =   32
         Top             =   420
         Width           =   870
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ข้อมูลประเภทบัญชี"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   300
         Left            =   9400
         TabIndex        =   31
         Top             =   250
         Width           =   1890
      End
   End
   Begin VB.CommandButton cmdPrepare 
      Caption         =   "จัดทำผังบัญชี"
      Height          =   375
      Left            =   0
      TabIndex        =   13
      Top             =   6700
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS502"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS502"
Private Const SCREEN_ID = "ACCS502"
Private Const TITLE_NAME = "ข้อมูลผังบัญชี"
Private iMode As Enum_ScrMode

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private mFromWarningPage As Boolean
Private mBudgetYear As String

Private Enum COL
   BUDGET_YEAR = 0
   ACC_GENUS_ID
   ACC_GENUS_CODE
   ACC_GENUS_NAME
   ACC_CATEGORY_ID
   ACC_GENUS_GROUP
   Status
   Create_User
   Create_Date
   Update_User
   Update_Date
   count
End Enum

Public Property Let P_FROM_WARNING_PAGE(pValue As Boolean)
   mFromWarningPage = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And obj.name <> "txtYear" Then
         obj.Text = ""
      End If
      If (TypeOf obj Is CheckBox) Then
         obj.value = 1
      End If
      If (TypeOf obj Is ComboBox) Then
         obj.listindex = -1
      End If
   Next obj



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
         obj.Locked = Not pFlag
      End If

      If TypeOf obj Is CheckBox Then
         obj.Enabled = pFlag
      End If
      
      If TypeOf obj Is ComboBox Then
         obj.Enabled = pFlag
      End If
   Next
   If iMode = edit Then
      txtYear.Locked = True
   Else
      txtYear.Locked = False
   End If

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetControl", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
 ValidateData = False
 
   Dim i As Long
   
'   If Len(Trim$(txtYear.Text)) <> 4 Then
'      If Trim$(txtYear.Text) = "" Then
'         Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      Else
'         Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      End If
'      mLock.UnlockUI
'      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
'      GoTo BEFORE_EXIT
'   End If

   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCode.Visible And txtCode.Enabled Then txtCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtName.Visible And txtName.Enabled Then txtName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboGroup.listindex < 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboGroup.Visible And cboGroup.Enabled Then cboGroup.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtNickName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblNickName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtNickName.Visible And txtNickName.Enabled Then txtNickName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If iMode = edit Then
      i = grdData.row
   ElseIf iMode = Add Then
      i = 0
   End If
   
   If Not ChkDupGridData(mCArray, txtCode.Text, i, COL.ACC_GENUS_CODE, lblCode.Caption) Then
      mLock.UnlockUI
      If txtCode.Visible And txtCode.Enabled Then txtCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ChkDupGridData(mCArray, txtName.Text, i, COL.ACC_GENUS_NAME, lblName.Caption) Then
      mLock.UnlockUI
      If txtName.Visible And txtName.Enabled Then txtName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ChkDupGridData(mCArray, txtNickName.Text, i, COL.ACC_GENUS_GROUP, lblNickName.Caption) Then
      mLock.UnlockUI
      If txtNickName.Visible And txtNickName.Enabled Then txtNickName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetMode_Prepare(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case mode
      Case Initial
         cmdPrepare.Visible = False
         cmdPrepare.Enabled = False
      Case Ready
         cmdPrepare.Visible = True
         cmdPrepare.Enabled = cBoolTag(cmdPrepare.tag)
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode_Prepare")
   Err.Raise gErrhandler.LastErrNo, "SetMode_Prepare", gErrhandler.LastErrMsg
End Sub

Private Sub setmode_Acc(mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   If grdData.ItemCount > 0 Then
      cmdItemAccount.Visible = True
      cmdItemAccount.Enabled = cBoolTag(cmdItemAccount.tag)
   Else
      cmdItemAccount.Visible = False
      cmdItemAccount.Enabled = False
   End If
   Select Case mode
      Case Initial
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         
         cmdSave.Visible = False
         cmdSave.Enabled = False
         
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         
         grdData.Enabled = True
                  
      Case Add, edit
         If mode = Add Then
            cmdAdd.Visible = True
            cmdAdd.Enabled = False
            cmdEdit.Visible = False
            cmdEdit.Enabled = False
         Else
            cmdAdd.Visible = False
            cmdAdd.Enabled = False
            cmdEdit.Visible = True
            cmdEdit.Enabled = False
         End If

         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         
         cmdSave.Visible = True
         cmdSave.Enabled = True
         
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         
         cmdItemAccount.Visible = False
         cmdItemAccount.Enabled = False
         
         grdData.Enabled = False
        
         Call SetMode_Prepare(Initial)
      Case Ready
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         
         cmdEdit.Visible = True
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         
         cmdDelete.Visible = True
         cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         
         cmdSave.Visible = False
         cmdSave.Enabled = False
         
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         
         grdData.Enabled = True
         
         Call SetMode_Prepare(Initial)
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setmode_Acc")
   Err.Raise gErrhandler.LastErrNo, "setmode_Acc", gErrhandler.LastErrMsg
End Sub


Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   i = grdData.row

   txtCode.Text = mCArray.DATA(i, COL.ACC_GENUS_CODE)
   txtName.Text = mCArray.DATA(i, COL.ACC_GENUS_NAME)
   cboGroup.Text = mCArray.DATA(i, COL.ACC_CATEGORY_ID)
   txtNickName.Text = mCArray.DATA(i, COL.ACC_GENUS_GROUP)

   If mCArray.DATA(i, COL.Status) = ACTIVE_NAME Then
      ChkStatus.value = 1
   Else
      ChkStatus.value = 0
   End If

   txtCreateUser.Text = mCArray.DATA(i, COL.Create_User)
   txtCreateDate.Text = mCArray.DATA(i, COL.Create_Date)
   txtUpdateUser.Text = mCArray.DATA(i, COL.Update_User)
   txtUpdateDate.Text = mCArray.DATA(i, COL.Update_Date)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงประเภทบัญชีหลัก", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทบัญชี", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมวดบัญชี", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มรหัสบัญชีย่อย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   m_TotalWidth = 17
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

   grdData.Columns(1).Width = 0
   grdData.Columns(2).Width = 0
   grdData.Columns(3).Width = 1530
   grdData.Columns(4).Width = 4605
   grdData.Columns(5).Width = 1575
   grdData.Columns(6).Width = 1500
   grdData.Columns(7).Width = 1425


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional ByRef retCode As Long) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData() As String
   Dim i As Long
   Dim cls As clsPipeData
      
   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtYear.Text)) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

      
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_LstAccGenus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   retCode = val(gSaSc.SASDGetValue(rcode, "RET_CODE"))
   If retCode = RET_DATA_NOT_FOUND Then
      GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.ACC_GENUS_ID, "ACC_GENUS_ID")
   Call cls.SetValue(COL.ACC_GENUS_CODE, "ACC_GENUS_CODE")
   Call cls.SetValue(COL.ACC_GENUS_NAME, "ACC_GENUS_NAME")
   Call cls.SetValue(COL.ACC_CATEGORY_ID, "ACC_CATEGORY_ID")
   Call cls.SetValue(COL.ACC_GENUS_GROUP, "ACC_GENUS_GROUP")
   Call cls.SetValue(COL.Status, "STATUS")
   Call cls.SetValue(COL.Create_User, "CREATE_USER")
   Call cls.SetValue(COL.Create_Date, "CREATE_DATETIME")
   Call cls.SetValue(COL.Update_User, "UPDATE_USER")
   Call cls.SetValue(COL.Update_Date, "UPDATE_DATETIME")
   
   ReDim pData(COL.count)
   For i = 0 To Rowcount - 1
      pData(COL.BUDGET_YEAR) = cls.GetValue(COL.BUDGET_YEAR)
      pData(COL.ACC_GENUS_ID) = cls.GetValue(COL.ACC_GENUS_ID)
      pData(COL.ACC_GENUS_CODE) = cls.GetValue(COL.ACC_GENUS_CODE)
      pData(COL.ACC_GENUS_NAME) = cls.GetValue(COL.ACC_GENUS_NAME)
      pData(COL.ACC_CATEGORY_ID) = cls.GetValue(COL.ACC_CATEGORY_ID)
      Select Case pData(COL.ACC_CATEGORY_ID)
      Case 1
         pData(COL.ACC_CATEGORY_ID) = "สินทรัพย์"
      Case 2
         pData(COL.ACC_CATEGORY_ID) = "หนี้สิน"
      Case 3
         pData(COL.ACC_CATEGORY_ID) = "ทุน"
      Case 4
         pData(COL.ACC_CATEGORY_ID) = "รายได้"
      Case 5
         pData(COL.ACC_CATEGORY_ID) = "ค่าใช้จ่าย"
      End Select

      pData(COL.ACC_GENUS_GROUP) = cls.GetValue(COL.ACC_GENUS_GROUP)
      
      pData(COL.Status) = cls.GetValue(COL.Status)
      If pData(COL.Status) = ACTIVE_CODE Then
         pData(COL.Status) = ACTIVE_NAME
      Else
         pData(COL.Status) = CANCEL_NAME
      End If

      pData(COL.Create_User) = cls.GetValue(COL.Create_User)
      pData(COL.Create_Date) = ThaiDate(cls.GetValue(COL.Create_Date))
      pData(COL.Update_User) = cls.GetValue(COL.Update_User)
      pData(COL.Update_Date) = ThaiDate(cls.GetValue(COL.Update_Date))
      mCArray.Add pData
   Next i


   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadComboData() As Boolean
On Error GoTo ErrHandle

   LoadComboData = False

'************* ACCOUNT CATEGORY *************
   cboGroup.Clear
   cboGroup.AddItem "สินทรัพย์"
   cboGroup.AddItem "หนี้สิน"
   cboGroup.AddItem "ทุน"
   cboGroup.AddItem "รายได้"
   cboGroup.AddItem "ค่าใช้จ่าย"
   
   LoadComboData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   Err.Raise gErrhandler.LastErrNo, "LoadComboData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim sBudgetYear As String
   Dim sAccGenusID As String
   Dim sAccGenusCode As String
   Dim sAccGenusName As String
   Dim sAccCategoryID As String
   Dim sAccGenusGroup As String
   Dim Status As String
   Dim sORG_ID As String
   Dim i As Long

   SaveData = False

   sBudgetYear = Trim$(txtYear.Text)
   sAccGenusCode = Trim$(txtCode.Text)
   sAccGenusName = Trim$(txtName.Text)

   sAccCategoryID = cboGroup.listindex + 1
   
   sAccGenusGroup = Trim$(txtNickName.Text)
   
   sORG_ID = gUser.ORG_ID

   If ChkStatus.value = 0 Then
      Status = CANCEL_CODE
   Else
      Status = ACTIVE_CODE
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_GENUS_CODE", sAccGenusCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_GENUS_NAME", sAccGenusName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_CATEGORY_ID", sAccCategoryID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_GENUS_GROUP", sAccGenusGroup) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A5_InsAccGenus", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      sAccGenusID = Trim$(mCArray.DATA(grdData.row, COL.ACC_GENUS_ID))
      If Not SASDAddVar(gSaSc, pSASD, "ACC_GENUS_ID", sAccGenusID) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A5_UpdAccGenus", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Code As String
   Dim budgetYear As String
   Dim sORG_ID As String

   DeleteData = False
   Code = Trim$(mCArray.DATA(grdData.RowIndex(grdData.row), COL.ACC_GENUS_ID))
   budgetYear = Trim$(mCArray.DATA(grdData.RowIndex(grdData.row), COL.BUDGET_YEAR))
   sORG_ID = gUser.ORG_ID

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_GENUS_ID", Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", budgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A5_DelAccGenus", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function addNewBudgetYear() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim sBudgetYear As String
   Dim sORG_ID As String
   Dim i As Long

   addNewBudgetYear = False

   sBudgetYear = Trim$(txtYear.Text)
   sORG_ID = gUser.ORG_ID
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A5_PrepareAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   addNewBudgetYear = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "addNewBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "addNewBudgetYear", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrepare_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Len(Trim$(txtYear.Text)) <> 4 Then
      If Trim$(txtYear.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      mLock.UnlockUI
      If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not addNewBudgetYear Then GoTo BEFORE_EXIT
   
   Call LoadData
   If Not grdData.ItemCount > 0 Then
      iMode = Initial
   Else
      iMode = Ready
   End If
   
   Call SetFocusGrid
   Call SetControl(False)
   Call setmode_Acc(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrepare_Click")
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
      
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   Call setmode_Acc(iMode)
   Call SetControl(False)
   Call SetFocusGrid
   
   txtYear.Enabled = True
   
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


Private Sub cmdAdd_Click()
On Error GoTo ErrHandle


   iMode = Add
   
   txtCode.Text = ""
   txtName.Text = ""
   cboGroup.listindex = -1
   txtNickName.Text = ""
   ChkStatus.value = 1
   
   Call SetControl(True)
   Call setmode_Acc(iMode)

   
   If txtCode.Visible And txtCode.Enabled Then txtCode.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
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
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call LoadData
   If Not grdData.Rowcount > 0 Then
      Call ClearField
      iMode = Initial
   Else
      Call SetFocusGrid
      iMode = Ready
   End If
   
   Call setmode_Acc(iMode)
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = edit
   
   Call SetControl(True)
   Call setmode_Acc(iMode)
   
   If txtCode.Visible And txtCode.Enabled Then txtCode.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdItemAccount_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmACCS503
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   Set frm = New frmACCS503
   
   frm.ACC_GENUS_ID = mCArray(grdData.row, COL.ACC_GENUS_ID)
   frm.BUDGET_YEAR = mCArray(grdData.row, COL.BUDGET_YEAR)
   frm.ACC_GENUS_CODE = mCArray(grdData.row, COL.ACC_GENUS_CODE)
   frm.ACC_GENUS_NAME = mCArray(grdData.row, COL.ACC_GENUS_NAME)
   Load frm
   
   Call Openform_Child(frm, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdItemAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   Dim strChk As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   strChk = txtCode.Text
   If iMode = Add Then
      Call LoadData
   Else
      mCArray.DATA(grdData.row, COL.ACC_GENUS_CODE) = txtCode.Text
      mCArray.DATA(grdData.row, COL.ACC_GENUS_NAME) = txtName.Text
      mCArray.DATA(grdData.row, COL.ACC_CATEGORY_ID) = cboGroup.Text
      mCArray.DATA(grdData.row, COL.ACC_GENUS_GROUP) = txtNickName.Text
      If ChkStatus.value Then
         mCArray.DATA(grdData.row, COL.Status) = ACTIVE_NAME
      Else
         mCArray.DATA(grdData.row, COL.Status) = CANCEL_NAME
      End If
   
      Call mCGridEX.RefreshRowIndex(grdData.row)
   End If
   
   If iMode = edit Then
      If Not grdData.Rowcount > 0 Then
         iMode = Initial
      Else
         iMode = Ready
      End If
      Call SetFocusGrid
      Call SetControl(False)
      Call setmode_Acc(iMode)
   End If
   grdData.row = mCArray.FindPattern(COL.ACC_GENUS_CODE, strChk)
   If iMode = Add Then
      Call ClearField
   End If
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtCode.Visible And txtCode.Enabled Then txtCode.SetFocus
   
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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
      
   Me.tag = SCREEN_ID
   cmdPrepare.tag = "PREPARE"
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdItemAccount.tag = "DETAIL_DTL"
   cmdTmpSearch.tag = "SEARCH"
   
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   Call LoadComboData
   Call SetControl(False)

   iMode = Initial
   
   Call setmode_Acc(iMode)
   Call SetMode_Prepare(Initial)
   txtYear.Text = gUser.Default_Budget_Year
   
   If mFromWarningPage Then
      txtYear.Text = mBudgetYear
      Call SetMode_Prepare(Ready)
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   If mFromWarningPage Then
      frmACCS531.ReloadData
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


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS502 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub


Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
      
         If grdData.row = -1 Then
            grdData.row = 0
         End If
      
         txtCode.Text = mCArray(grdData.row, COL.ACC_GENUS_CODE)
         txtName.Text = mCArray(grdData.row, COL.ACC_GENUS_NAME)
         cboGroup.Text = mCArray(grdData.row, COL.ACC_CATEGORY_ID)
         txtNickName.Text = mCArray(grdData.row, COL.ACC_GENUS_GROUP)


         If mCArray(grdData.row, COL.Status) = ACTIVE_NAME Then
            ChkStatus.value = 1
         Else
            ChkStatus.value = 0
         End If

         txtCreateUser.Text = mCArray(grdData.row, COL.Create_User)
         txtCreateDate.Text = mCArray(grdData.row, COL.Create_Date)
         txtUpdateUser.Text = mCArray(grdData.row, COL.Update_User)
         txtUpdateDate.Text = mCArray(grdData.row, COL.Update_Date)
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

Private Sub txtCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNickName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtNickName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNickName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   
   iMode = Initial

   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
      
   Call ClearField

   Call SetControl(False)
   Call SetMode_Prepare(Initial)
   Call setmode_Acc(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   Dim retCode As Long
   Dim sMsg As String
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode <> "13" Then GoTo BEFORE_EXIT
   If Not CheckKeyDown_Permission(cmdTmpSearch.tag, KeyCode) Then GoTo BEFORE_EXIT
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not LoadData(retCode) Then
      If retCode = RET_DATA_NOT_FOUND Then
         sMsg = "ยังไม่ได้จัดทำผังบัญชีปีงบประมาณ " & Trim$(txtYear.Text) & vbCrLf & "ต้องการจัดทำหรือไม่"
         If MsgBox(sMsg, vbYesNo + vbQuestion + vbDefaultButton1, MSG_TITLE_QUESTION) = vbNo Then
            SetMode_Prepare (Initial)
            GoTo BEFORE_EXIT
         Else
            SetMode_Prepare (Ready)
         End If
      Else
            GoTo BEFORE_EXIT
      End If
   End If

   
   Call SetControl(False)

   If grdData.Rowcount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
   End If
   
   txtYear.Enabled = True
   
   Call setmode_Acc(iMode)

   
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
