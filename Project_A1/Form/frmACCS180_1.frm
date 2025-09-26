VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS180_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7890
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7890
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   17
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   1380
      TabIndex        =   6
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   5
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   1
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1005
         Left            =   120
         TabIndex        =   9
         Top             =   120
         Width           =   11535
         Begin EMS.SmartTextBox txtCode 
            Height          =   315
            Left            =   1800
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   600
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   5220
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   600
            Width           =   6285
            _ExtentX        =   11086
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
         Begin EMS.SmartTextBox txtBudgetType 
            Height          =   315
            Left            =   1800
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   240
            Width           =   1815
            _ExtentX        =   3201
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
         Begin EMS.SmartTextBox txtGroupName 
            Height          =   315
            Left            =   5220
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   240
            Width           =   6285
            _ExtentX        =   11086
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
         Begin VB.Label lblGroupName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อประเภทค่าใช้จ่าย  "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3750
            TabIndex        =   18
            Top             =   270
            Width           =   1485
         End
         Begin VB.Label lblName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อรายการค่าใช้จ่าย  "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3765
            TabIndex        =   15
            Top             =   645
            Width           =   1470
         End
         Begin VB.Label lblCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสรายการค่าใช้จ่าย "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   210
            TabIndex        =   14
            Top             =   645
            Width           =   1515
         End
         Begin VB.Label lblType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งบ  "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1455
            TabIndex        =   13
            Top             =   285
            Width           =   270
         End
      End
      Begin VB.CommandButton cmdAccount 
         Caption         =   "..."
         Height          =   315
         Left            =   2310
         TabIndex        =   8
         Top             =   6330
         Width           =   375
      End
      Begin GridEX20.GridEX grdData 
         Height          =   5025
         Left            =   90
         TabIndex        =   2
         Top             =   1200
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   8864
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
         FormatStyle(1)  =   "frmACCS180_1.frx":0000
         FormatStyle(2)  =   "frmACCS180_1.frx":015C
         FormatStyle(3)  =   "frmACCS180_1.frx":020C
         FormatStyle(4)  =   "frmACCS180_1.frx":02C0
         FormatStyle(5)  =   "frmACCS180_1.frx":0398
         FormatStyle(6)  =   "frmACCS180_1.frx":0450
         FormatStyle(7)  =   "frmACCS180_1.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS180_1.frx":0550
      End
      Begin EMS.SmartTextBox txtAccCode 
         Height          =   315
         Left            =   1530
         TabIndex        =   3
         Top             =   6330
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox txtAccName 
         Height          =   315
         Left            =   2730
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   6330
         Width           =   5145
         _ExtentX        =   9075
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
      Begin VB.Label lblAccount 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสบัญชี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   765
         TabIndex        =   4
         Top             =   6375
         Width           =   630
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   0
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
End
Attribute VB_Name = "frmACCS180_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS180_1"
Private Const SCREEN_ID = "ACCS180_1"
Private Const TITLE_NAME = "รายละเอียดรหัสบัญชี"

Private iMode As Enum_ScrMode

Private Enum COL
   C_ACC_CODE = 0
   C_ACC_NAME
   C_EXP_D_ID
   C_EXP_ID
   C_ACC_ID
   C_BUDGET_YEAR
   C_COUNT
End Enum

Private mEXP_ID As String
Private mBUDGET_YEAR As String

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Public Property Let P_EXP_ID(pData As String)
   mEXP_ID = pData
End Property

Public Property Let P_BUDGET_YEAR(pData As String)
   mBUDGET_YEAR = pData
End Property

Private Sub cmdAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS522
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS522
   frm.BUDGET_YEAR = mBUDGET_YEAR
   frm.gSRH_FLAG = "A"
   
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtAccCode.text = frm.gAcc_code
      txtAccName.text = frm.gAcc_name
      txtAccCode.tag = frm.gAcc_id
   End If
   
   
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   iMode = Add
   txtAccCode.text = ""
   txtAccName.text = ""
   
   Call SetLocalMode(iMode)
   If txtAccCode.Enabled Then txtAccCode.SetFocus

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
   
   If grdData.Rowcount > 0 Then
      iMode = Ready
      Call SetFocusGrid
   Else
      iMode = Initial
      txtAccCode.text = ""
   End If
   
   Call SetLocalMode(iMode)
      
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
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call LoadData
   If grdData.Rowcount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
      txtAccCode.text = ""
      txtAccName.text = ""
      txtAccCode.tag = ""
   End If
   
   Call SetLocalMode(iMode)
   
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

   Dim stmp As String
   
   stmp = txtAccCode.text
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
   If Not LoadData Then
      iMode = Initial
   Else
      iMode = Ready
   End If
   
   grdData.row = mCArray.FindPattern(COL.C_ACC_CODE, stmp)
   
   Call SetLocalMode(iMode)
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   If grdData.Enabled Then grdData.SetFocus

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
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdDelete.tag = "DELETE"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SetTabIndex
   
   Call LoadData
   If grdData.Rowcount > 0 Then
      iMode = Ready
      If Not mLock Is Nothing Then mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then grdData.SetFocus
   Else
      iMode = Initial
      If Not mLock Is Nothing Then mLock.UnlockUI
      If cmdAdd.Visible And cmdAdd.Enabled Then cmdAdd.SetFocus
   End If
   
   Call SetLocalMode(iMode)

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

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtAccCode.text = mCArray(grdData.row, COL.C_ACC_CODE)
   txtAccName.text = mCArray(grdData.row, COL.C_ACC_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case Mode
      Case Initial
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         
         grdData.Enabled = True
         txtAccCode.Locked = True
         cmdAccount.Enabled = False
         
      Case Add
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         
         grdData.Enabled = False
         txtAccCode.Locked = False
         cmdAccount.Enabled = True
         
      Case Ready
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdDelete.Visible = True
         cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         
         grdData.Enabled = True
         txtAccCode.Locked = True
         cmdAccount.Enabled = False
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setLocalMode")
   Err.Raise gErrhandler.LastErrNo, "setLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim sAcc_id As String
   Dim sAcc_code As String
   Dim sAcc_name As String

   ValidateData = False
   
'''   If Not AccValidate_Account(txtAccCode.text, lblAccount.Caption, True) Then
'''      mLock.UnlockUI
'''      If txtAccCode.Visible And txtAccCode.Enabled Then txtAccCode.SetFocus
'''      GoTo BEFORE_EXIT
'''   End If
   
   If txtAccName.text = "" Then
      If Not GetAccountLookup(mBUDGET_YEAR, txtAccCode.text, sAcc_id, sAcc_code, sAcc_name, , "A") Then
         GoTo BEFORE_EXIT
      End If
      txtAccName.text = sAcc_name
      txtAccCode.text = sAcc_code
      txtAccCode.tag = sAcc_id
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
   Dim Rowcount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   Dim sBUDGET_TYPE As String

   LoadData = False

   mCArray.Clear
      

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "EXP_ID", mEXP_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_LstExpenseD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = Val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   sBUDGET_TYPE = SASDGetValue(gSaSc, rcode, "BUDGET_TYPE")
   
   Select Case sBUDGET_TYPE
      Case CONST_BUDGET_TYPE_P
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_P
      Case CONST_BUDGET_TYPE_O
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_O
      Case CONST_BUDGET_TYPE_I
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_I
      Case CONST_BUDGET_TYPE_H
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_H
      Case CONST_BUDGET_TYPE_E
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_E
   End Select
   
   txtCode.text = SASDGetValue(gSaSc, rcode, "EXP_CODE")
   txtName.text = SASDGetValue(gSaSc, rcode, "EXP_NAME")
   txtGroupName.text = SASDGetValue(gSaSc, rcode, "EXP_GROUP_NAME")
   
   If Rowcount > 0 Then
      Set cls = New clsPipeData
      Call cls.Init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)
      Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
      Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
      Call cls.SetValue(COL.C_EXP_D_ID, "EXP_D_ID")
      Call cls.SetValue(COL.C_EXP_ID, "EXP_ID")
      Call cls.SetValue(COL.C_ACC_ID, "ACC_ID")
      Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
      
      For i = 0 To Rowcount - 1
         pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
         pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
         pData(COL.C_EXP_D_ID) = cls.GetValue(COL.C_EXP_D_ID)
         pData(COL.C_EXP_ID) = cls.GetValue(COL.C_EXP_ID)
         pData(COL.C_ACC_ID) = cls.GetValue(COL.C_ACC_ID)
         pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
         
         mCArray.Add pData
      Next i
   End If
      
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

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim sAcc_id As String

   SaveData = False

   sAcc_id = txtAccCode.tag
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", sAcc_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXP_ID", mEXP_ID) Then GoTo BEFORE_EXIT
   
   
   If Not modUtil.CallService(gSaSc, "A1_InsExpenseD", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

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
   Dim sEXP_D_ID As String

   DeleteData = False
   
   sEXP_D_ID = mCArray(grdData.row, COL.C_EXP_D_ID)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXP_D_ID", sEXP_D_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_DelExpenseD", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   grdData.TabIndex = Index
   Index = Index + 1
   txtAccCode.TabIndex = Index
   Index = Index + 1
   cmdAccount.TabIndex = Index
   Index = Index + 1
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชีเงินทุนฯ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี", 7, jgexAlignLeft)
   
   m_TotalWidth = 10
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS180_1 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtAccCode.text = mCArray(grdData.row, COL.C_ACC_CODE)
   txtAccName.text = mCArray(grdData.row, COL.C_ACC_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_Change()
On Error GoTo ErrHandle

   txtAccName.text = ""
   txtAccCode.tag = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_Keypress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sAcc_id As String
   Dim sAcc_code As String
   Dim sAcc_name As String
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetAccountLookup(mBUDGET_YEAR, txtAccCode.text, sAcc_id, sAcc_code, sAcc_name, , "A") Then
         GoTo BEFORE_EXIT
   End If
   
   txtAccCode.text = sAcc_code
   txtAccName.text = sAcc_name
   txtAccCode.tag = sAcc_id

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
