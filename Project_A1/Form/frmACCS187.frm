VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS187 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   -225
   ClientTop       =   1590
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7260
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   24
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   14
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   3
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   1785
         Left            =   90
         TabIndex        =   15
         Top             =   4410
         Width           =   11535
         Begin VB.CheckBox chkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   225
            Left            =   2190
            TabIndex        =   23
            Top             =   1440
            Value           =   1  'Checked
            Width           =   1065
         End
         Begin VB.ComboBox cboType 
            Height          =   315
            Left            =   2190
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   270
            Width           =   1455
         End
         Begin EMS.SmartTextBox txtNo 
            Height          =   315
            Left            =   2190
            TabIndex        =   17
            Top             =   630
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   2190
            TabIndex        =   18
            Top             =   1020
            Width           =   7425
            _ExtentX        =   13097
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   100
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
         Begin VB.Label lblType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1905
            TabIndex        =   22
            Top             =   285
            Width           =   180
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   1620
            TabIndex        =   21
            Top             =   1425
            Width           =   465
         End
         Begin VB.Label lblNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลำดับที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1605
            TabIndex        =   20
            Top             =   675
            Width           =   480
         End
         Begin VB.Label lblName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อประเภทค่าใช้จ่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   690
            TabIndex        =   19
            Top             =   1065
            Width           =   1395
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   4
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   12
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   11
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   10
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   9
            Top             =   60
            Width           =   735
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4200
         Left            =   90
         TabIndex        =   13
         Top             =   210
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   7408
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS187.frx":0000
         FormatStyle(2)  =   "frmACCS187.frx":015C
         FormatStyle(3)  =   "frmACCS187.frx":020C
         FormatStyle(4)  =   "frmACCS187.frx":02C0
         FormatStyle(5)  =   "frmACCS187.frx":0398
         FormatStyle(6)  =   "frmACCS187.frx":0450
         FormatStyle(7)  =   "frmACCS187.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS187.frx":0550
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   2
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   0
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   25
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS187"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS187"
Private Const SCREEN_ID = "ACCS187"
Private Const TITLE_NAME = "ข้อมูลประเภทค่าใช้จ่าย"

Private Const P_TYPE = "บุคลากร"
Private Const O_TYPE = "ดำเนินงาน"
Private Const I_TYPE = "ลงทุน"
Private Const H_TYPE = "ลงทุนอื่น"
Private Const E_TYPE = "รายจ่ายอื่น"

Private iMode As Enum_ScrMode
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCnt_P_Type As Long
Private mCnt_O_Type As Long
Private mCnt_I_Type As Long
Private mCnt_H_Type As Long
Private mCnt_E_Type As Long


Private Enum COL
   C_BUDGET_TYPE_NAME = 0
   C_ORDER_NO
   C_EXP_GROUP_NAME
   C_STATUS
   C_EXP_GROUP_ID
   C_BUDGET_TYPE
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum

Private Sub cboType_Click()
On Error GoTo ErrHandle

   Call DefaultOrderNo
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DefaultOrderNo()
On Error GoTo ErrHandle
   
   Select Case cboType.text
      Case P_TYPE
         txtNo.text = str(mCnt_P_Type + 1)
      Case O_TYPE
         txtNo.text = str(mCnt_O_Type + 1)
      Case I_TYPE
         txtNo.text = str(mCnt_I_Type + 1)
      Case H_TYPE
         txtNo.text = str(mCnt_H_Type + 1)
      Case E_TYPE
         txtNo.text = str(mCnt_E_Type + 1)
      Case Else
         txtNo.text = ""
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultOrderNo")
   Err.Raise gErrhandler.LastErrNo, "DefaultOrderNo", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   
   Call ClearData
   Call SetModeAndControl(Add, True)
   
   If cboType.Visible And cboType.Enabled Then
      cboType.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   
   mLock.UnlockUI
   If mCArray.ItemCount <= 0 Then
      Call ClearData
      Call SetModeAndControl(initial, False)
      If cmdAdd.Visible And cmdAdd.Enabled Then
         cmdAdd.SetFocus
      End If
   Else
      Call SetFocusGrid
      Call SetModeAndControl(Ready, False)
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim tmpRow As Integer
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim str As String
   
   str = Replace$(TITLE_NAME, "ข้อมูล", "")
   
   If MsgBox(GetMsg(Delete_Data_Confirm, str), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then
      tmpRow = grdData.row
      If Not LoadData Then
         GoTo BEFORE_EXIT
      End If
      If grdData.RowCount > 0 Then
         grdData.row = tmpRow
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   mLock.UnlockUI
   
   If mCArray.ItemCount > 0 Then
      Call SetModeAndControl(Ready, False)
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
   Else
      Call SetModeAndControl(initial, False)
      If cmdAdd.Visible And cmdAdd.Enabled Then
         cmdAdd.SetFocus
      End If
   End If
   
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
   
   Call SetModeAndControl(edit, True)
   
   If cboType.Visible And cboType.Enabled Then
      cboType.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim blnSuccess As Boolean
   Dim strFindRow As String
   
   If iMode = Add Then
      strFindRow = Trim$(txtName.text)
   ElseIf iMode = edit Then
      strFindRow = mCArray.DATA(grdData.row, COL.C_EXP_GROUP_ID)
   End If
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   blnSuccess = True
   If Not SaveData Then
      blnSuccess = False

      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   If iMode = Add Then
      grdData.row = mCArray.FindItem(COL.C_EXP_GROUP_NAME, strFindRow)
   ElseIf iMode = edit Then
      grdData.row = mCArray.FindItem(COL.C_EXP_GROUP_ID, strFindRow)
   End If
   
   If blnSuccess Then
      Call SetModeAndControl(Ready, False)
   End If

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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call initGrid
   Call SetProperty
   Call SetTabIndex
   Call InitData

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

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cboType.TabIndex = Index
   Index = Index + 1
   txtNo.TabIndex = Index
   Index = Index + 1
   txtName.TabIndex = Index
   Index = Index + 1
   chkStatus.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"

   Call InitForm_Style(Me, True, True)
   
   cboType.Clear
   cboType.AddItem P_TYPE
   cboType.AddItem O_TYPE
   cboType.AddItem I_TYPE
   cboType.AddItem H_TYPE
   cboType.AddItem E_TYPE
   
   If Not LoadData Then
      Call SetModeAndControl(initial, False)
      GoTo BEFORE_EXIT
   End If
   
   Call SetModeAndControl(Ready, False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtNo.Enabled = True
   txtNo.TabStop = True
   txtNo.alignment = vbCenter
   txtNo.InputStyle = eNumberOnly
   txtNo.MaxLength = 6
   txtNo.MaxValue = 0
   
   txtName.Enabled = True
   txtName.TabStop = True
   txtName.alignment = vbLeftJustify
   txtName.InputStyle = eNormal
   txtName.MaxLength = 100
   txtName.MaxValue = 0
   
   chkStatus.TabStop = True
   chkStatus.Enabled = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If cboType.text = "" Then
      MsgBox GetMsg(Missing_Data, lblType.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboType.Visible And cboType.Enabled Then
         cboType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtNo.text, lblNo.Caption, 1, 6, True) Then
      mLock.UnlockUI
      If txtNo.Visible And txtNo.Enabled Then
         txtNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Val(Trim$(txtNo.text)) < 1 Then
       MsgBox GetMsg(Invalid_Data, lblNo.Caption, " (ต้องมากกว่า 0)  "), vbExclamation, MSG_TITLE_EXCLAMATION
       mLock.UnlockUI
       If txtNo.Visible And txtNo.Enabled Then
         txtNo.SetFocus
      End If
       GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtName.text, lblName.Caption, 1, 100, True) Then
      mLock.UnlockUI
      If txtName.Visible And txtName.Enabled Then
         txtName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim lngRow As Long
   
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   lngRow = grdData.row
   
   Select Case mCArray(lngRow, COL.C_BUDGET_TYPE)
      Case CONST_BUDGET_TYPE_P
         cboType.text = P_TYPE
      Case CONST_BUDGET_TYPE_O
         cboType.text = O_TYPE
      Case CONST_BUDGET_TYPE_I
         cboType.text = I_TYPE
      Case CONST_BUDGET_TYPE_H
         cboType.text = H_TYPE
      Case CONST_BUDGET_TYPE_E
         cboType.text = E_TYPE
   End Select
   
   txtNo.text = mCArray(lngRow, COL.C_ORDER_NO)
   txtName.text = mCArray(lngRow, COL.C_EXP_GROUP_NAME)
   
   If mCArray(lngRow, COL.C_STATUS) = ACTIVE_NAME Then
      chkStatus.value = CHECKED
   Else
      chkStatus.value = UNCHECKED
   End If
   
   txtCreateUser.text = mCArray(lngRow, COL.C_CREATE_USER)
   txtCreateDate.text = mCArray(lngRow, COL.C_CREATE_DATETIME)
   txtUpdateUser.text = mCArray(lngRow, COL.C_UPDATE_USER)
   txtUpdateDate.text = mCArray(lngRow, COL.C_UPDATE_DATETIME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle

   cboType.listindex = -1
   txtNo.text = ""
   txtName.text = ""
   chkStatus.value = CHECKED
   
   txtCreateUser.text = ""
   txtCreateDate.text = ""
   txtUpdateUser.text = ""
   txtUpdateDate.text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear
   
   mCnt_P_Type = 0
   mCnt_O_Type = 0
   mCnt_I_Type = 0
   mCnt_H_Type = 0
   mCnt_E_Type = 0
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstExpenseGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = Val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
      
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, RowCount, COL.C_COUNT, rcode)

   Call cls.SetValue(COL.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL.C_ORDER_NO, "ORDER_NO")
   Call cls.SetValue(COL.C_EXP_GROUP_NAME, "EXP_GROUP_NAME")
   Call cls.SetValue(COL.C_STATUS, "STATUS")
   Call cls.SetValue(COL.C_EXP_GROUP_ID, "EXP_GROUP_ID")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
  
   For i = 1 To RowCount
      pData(COL.C_BUDGET_TYPE) = cls.GetValue(COL.C_BUDGET_TYPE)
      pData(COL.C_ORDER_NO) = cls.GetValue(COL.C_ORDER_NO)
      pData(COL.C_EXP_GROUP_NAME) = cls.GetValue(COL.C_EXP_GROUP_NAME)
      pData(COL.C_STATUS) = cls.GetValue(COL.C_STATUS)
      pData(COL.C_EXP_GROUP_ID) = cls.GetValue(COL.C_EXP_GROUP_ID)
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_CREATE_DATETIME))
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      pData(COL.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_UPDATE_DATETIME))
      
      Select Case pData(COL.C_BUDGET_TYPE)
         Case CONST_BUDGET_TYPE_P
            pData(COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_P
            mCnt_P_Type = mCnt_P_Type + 1
         Case CONST_BUDGET_TYPE_O
            pData(COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_O
            mCnt_O_Type = mCnt_O_Type + 1
         Case CONST_BUDGET_TYPE_I
            pData(COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_I
            mCnt_I_Type = mCnt_I_Type + 1
          Case CONST_BUDGET_TYPE_H
            pData(COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_H
            mCnt_H_Type = mCnt_H_Type + 1
         Case CONST_BUDGET_TYPE_E
            pData(COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_E
            mCnt_E_Type = mCnt_E_Type + 1
      End Select
      
      If pData(COL.C_STATUS) = ACTIVE_CODE Then
         pData(COL.C_STATUS) = ACTIVE_NAME
      Else
         pData(COL.C_STATUS) = CANCEL_NAME
      End If
      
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

Private Sub QueryOrderNo(ByRef pCArray As CgrdArray, ByRef pOrderNo As Long, ByRef sType As String)
On Error GoTo ErrHandle

   Dim sTmpType As String
   Dim lngOrderNo As Long
   Dim lngCntOldType As Long
   Dim lngCntNewType As Long
   Dim sNo As String
   Dim lngRow As Long
   Dim i As Long

   sNo = Trim$(txtNo.text)
   If iMode <> Add Then
      lngRow = grdData.row
   Else
      lngRow = 0
   End If
   
   lngCntNewType = 0
   For i = 1 To pCArray.ItemCount
      If pCArray(i, COL.C_BUDGET_TYPE) = sType Then
         lngCntNewType = lngCntNewType + 1
      End If
   Next i
      
   lngCntOldType = 1
   
   If iMode = edit Then
      If pCArray(lngRow, COL.C_BUDGET_TYPE) <> sType Then
         For i = 1 To pCArray.ItemCount
            If i <> lngRow Then
               If pCArray(i, COL.C_BUDGET_TYPE) = pCArray(lngRow, COL.C_BUDGET_TYPE) Then
                  pCArray(i, COL.C_ORDER_NO) = lngCntOldType
                  lngCntOldType = lngCntOldType + 1
               End If
            End If
         Next i
         pCArray(lngRow, COL.C_BUDGET_TYPE) = sType
         If Val(sNo) > lngCntNewType + 1 Then
            pCArray(lngRow, COL.C_ORDER_NO) = lngCntNewType + 1
         Else
            pCArray(lngRow, COL.C_ORDER_NO) = Val(sNo)
         End If
         GoTo ADD_DATA_IN_NEW_TYPE
      End If
      
      
      For i = 1 To pCArray.ItemCount
         If pCArray(i, COL.C_BUDGET_TYPE) = sType Then
            If i <> lngRow Then
               If Val(pCArray(lngRow, COL.C_ORDER_NO)) <= Val(sNo) Then
                  If Val(pCArray(i, COL.C_ORDER_NO)) >= Val(pCArray(lngRow, COL.C_ORDER_NO)) Then
                     If Val(pCArray(i, COL.C_ORDER_NO)) <= Val(sNo) Then
                        pCArray(i, COL.C_ORDER_NO) = Val(pCArray(i, COL.C_ORDER_NO)) - 1
                     End If
                  End If
               ElseIf Val(pCArray(lngRow, COL.C_ORDER_NO)) > Val(sNo) Then
                  If Val(pCArray(i, COL.C_ORDER_NO)) >= Val(sNo) Then
                     If Val(pCArray(i, COL.C_ORDER_NO)) < Val(pCArray(lngRow, COL.C_ORDER_NO)) Then
                        pCArray(i, COL.C_ORDER_NO) = Val(pCArray(i, COL.C_ORDER_NO)) + 1
                     End If
                  End If
               End If
            End If
         End If
      Next i
      
      If Val(sNo) > lngCntNewType Then
         pCArray(lngRow, COL.C_ORDER_NO) = lngCntNewType
      Else
         pCArray(lngRow, COL.C_ORDER_NO) = Val(sNo)
      End If
   End If
   
   If iMode = Add Then
ADD_DATA_IN_NEW_TYPE:
      For i = 1 To pCArray.ItemCount
         If i <> lngRow Then
            If pCArray(i, COL.C_BUDGET_TYPE) = sType Then
               If Val(pCArray(i, COL.C_ORDER_NO)) >= Val(sNo) Then
                  pCArray(i, COL.C_ORDER_NO) = Val(pCArray(i, COL.C_ORDER_NO)) + 1
               End If
            End If
         End If
      Next i
   End If
   
   If iMode <> Add And iMode <> edit Then 'Delete
      For i = 1 To pCArray.ItemCount
         If i <> lngRow Then
            If pCArray(i, COL.C_BUDGET_TYPE) <> sTmpType Then
               sTmpType = pCArray(i, COL.C_BUDGET_TYPE)
               lngOrderNo = 1
            End If
         
            pCArray(i, COL.C_ORDER_NO) = lngOrderNo
            lngOrderNo = lngOrderNo + 1
         End If
      Next i
   End If
      
      If Val(sNo) > lngCntNewType + 1 Then
         pOrderNo = lngCntNewType + 1
      Else
         pOrderNo = Val(sNo)
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "QueryOrderNo")
   Err.Raise gErrhandler.LastErrNo, "QueryOrderNo", gErrhandler.LastErrMsg
End Sub

Private Function AddVar(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim sName As String
   Dim sType As String
   Dim sSTATUS As String
   Dim lngRow As Long
   Dim mTmpArray As CgrdArray
   Dim sNo As Long
   Dim lngNo As Long

   AddVar = False
   
   Set mTmpArray = New CgrdArray
   Call mTmpArray.Init(COL.C_COUNT)
   
   Call CloneMarray(mCArray, mTmpArray)
   
   Select Case cboType.text
      Case P_TYPE
         sType = CONST_BUDGET_TYPE_P
      Case O_TYPE
         sType = CONST_BUDGET_TYPE_O
      Case I_TYPE
         sType = CONST_BUDGET_TYPE_I
      Case H_TYPE
         sType = CONST_BUDGET_TYPE_H
      Case E_TYPE
         sType = CONST_BUDGET_TYPE_E
   End Select
   
   sName = Trim$(txtName.text)
   If chkStatus.value Then
      sSTATUS = ACTIVE_CODE
   Else
      sSTATUS = CANCEL_CODE
   End If
      
   If iMode <> Add Then
      lngRow = grdData.row
   Else
      lngRow = 0
   End If

   sNo = Trim$(txtNo.text)
     
   If Not SASDAddVar(gSaSc, pSASD, "EXP_GROUP_NAME", sName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", sType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
   
   Call QueryOrderNo(mTmpArray, lngNo, sType)
   
   For i = 1 To mCArray.ItemCount
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_GROUP_ID", mTmpArray(i, COL.C_EXP_GROUP_ID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ORDER_NO", mTmpArray(i, COL.C_ORDER_NO), i - 1) Then GoTo BEFORE_EXIT
            
   Next i
      
   If iMode <> Add Then
      If Not SASDAddVar(gSaSc, pSASD, "EXP_GROUP_ID", mCArray(lngRow, COL.C_EXP_GROUP_ID)) Then GoTo BEFORE_EXIT
   Else
         
      If Not SASDAddVar(gSaSc, pSASD, "ORDER_NO", lngNo) Then GoTo BEFORE_EXIT
   End If

   AddVar = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim i As Long


   SaveData = False

   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A1_InsExpenseGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not modUtil.CallService(gSaSc, "A1_UpdExpenseGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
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

   DeleteData = False
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_DelExpenseGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทค่าใช้จ่าย", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)

   m_TotalWidth = 13
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
'   grdData.Columns(COL.C_BUDGET_TYPE + 1).Width = 1850
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetModeAndControl(ByVal Mode As Enum_ScrMode, ByVal pVal As Boolean)
On Error GoTo ErrHandle

   iMode = Mode
   
   Call SetMode(Me, iMode)
   
   cboType.Enabled = pVal
   txtNo.Locked = Not pVal
   txtName.Locked = Not pVal
   chkStatus.Enabled = pVal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeAndControl")
   Err.Raise gErrhandler.LastErrNo, "SetModeAndControl", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS187 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   Call SetFocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
