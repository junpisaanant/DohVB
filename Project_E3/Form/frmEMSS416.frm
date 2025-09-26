VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS416 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS416.frx":0000
   ClientHeight    =   6900
   ClientLeft      =   630
   ClientTop       =   1710
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   120
      TabIndex        =   15
      Top             =   4200
      Width           =   11415
      Begin VB.CheckBox chkStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้"
         Height          =   255
         Left            =   2880
         TabIndex        =   4
         Top             =   1260
         Value           =   1  'Checked
         Width           =   615
      End
      Begin EMS.SmartTextBox txtNote 
         Height          =   300
         Left            =   2880
         TabIndex        =   3
         Top             =   900
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
         MultiLine       =   -1  'True
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtMachineType 
         Height          =   315
         Left            =   2880
         TabIndex        =   1
         Top             =   180
         Width           =   345
         _ExtentX        =   609
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtMachineBrand 
         Height          =   315
         Left            =   2880
         TabIndex        =   2
         Top             =   540
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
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
         Left            =   9360
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1740
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtUpdater 
         Height          =   315
         Left            =   6480
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   1740
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
         Left            =   3360
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1740
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtCreater 
         Height          =   315
         Left            =   720
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1740
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin VB.Label lblMachineType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสความก้าวหน้าการซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   960
         TabIndex        =   22
         Top             =   180
         Width           =   1875
      End
      Begin VB.Label lblMachineBrand 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อความก้าวหน้าการซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1020
         TabIndex        =   21
         Top             =   540
         Width           =   1815
      End
      Begin VB.Label lblNote 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   255
         Left            =   1980
         TabIndex        =   20
         Top             =   900
         Width           =   855
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   19
         Top             =   1740
         Width           =   735
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8280
         TabIndex        =   18
         Top             =   1740
         Width           =   975
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2520
         TabIndex        =   17
         Top             =   1740
         Width           =   735
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   255
         Left            =   120
         TabIndex        =   16
         Top             =   1740
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10440
      TabIndex        =   13
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9300
      TabIndex        =   12
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   11
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   10
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   9
      Top             =   6480
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11445
      _ExtentX        =   20188
      _ExtentY        =   7011
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   9
      Column(1)       =   "frmEMSS416.frx":0005
      Column(2)       =   "frmEMSS416.frx":0129
      Column(3)       =   "frmEMSS416.frx":0221
      Column(4)       =   "frmEMSS416.frx":033D
      Column(5)       =   "frmEMSS416.frx":043D
      Column(6)       =   "frmEMSS416.frx":0541
      Column(7)       =   "frmEMSS416.frx":0641
      Column(8)       =   "frmEMSS416.frx":0745
      Column(9)       =   "frmEMSS416.frx":0849
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS416.frx":0955
      FormatStyle(2)  =   "frmEMSS416.frx":0AB1
      FormatStyle(3)  =   "frmEMSS416.frx":0B61
      FormatStyle(4)  =   "frmEMSS416.frx":0C15
      FormatStyle(5)  =   "frmEMSS416.frx":0CED
      FormatStyle(6)  =   "frmEMSS416.frx":0DA5
      ImageCount      =   0
      PrinterProperties=   "frmEMSS416.frx":0E85
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   14
      Top             =   6480
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS416"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const CONST_COL_COUNT = 9
Private Const CONST_PROG_REPAIR_NUM = 0
Private Const CONST_PROG_REPAIR_CODE = 1
Private Const CONST_PROG_REPAIR_NAME = 2
Private Const CONST_REMARK = 3
Private Const CONST_STATUS = 4
Private Const CONST_CREATE_USER = 5
Private Const CONST_CREATE_DATE = 6
Private Const CONST_UPDATE_USER = 7
Private Const CONST_UPDATE_DATE = 8

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mUnitCode As String

Private mMode As Enum_ScrMode
Private mRecordCount As Long

Private mScreenNo As String
Private Const MODULE_NAME As String = "frmEMSS416"
Private mLock As New clsLockUI
Private Const FORM_TITLE As String = "กำหนดรหัสความก้าวหน้าการซ่อม "

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim lngRow As Long

   If MsgBox(GetMsg(Delete_Data_Confirm, "รหัสความก้าวหน้าการซ่อม"), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   lngRow = grdData.RowIndex(grdData.Row)
   If Not DeleteProgRepair Then
      GoTo BEFORE_EXIT
   End If

   If Not ListProgRepair Then
      GoTo BEFORE_EXIT
   End If

   If mRecordCount > 0 Then
      mMode = Ready
      grdData.Row = lngRow
      'Call SetFocusGrid(mMode, rTarget)
   Else
      mMode = Initial
   End If

   Call SetMode(Me, mMode)
   Call SetLocalMode

   Call FillData
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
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

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdAdd.Enabled = True
         cmdEdit.Enabled = True
         cmdAdd.Visible = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
      Case Enum_ScrMode.Add
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
      Case Enum_ScrMode.Edit
         cmdAdd.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   mMode = Add
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)
   Call SetLocalMode

   If grdData.Enabled And Me.Enabled Then
      grdData.SetFocus
   End If

   Call FillData

   Me.Enabled = True
   If grdData.Enabled Then
      grdData.SetFocus
   End If
   
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   mMode = Edit
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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
   err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim strID As String
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If mMode = Add Then
      If Not InsertProgRepair Then
         GoTo BEFORE_EXIT
      End If
      strID = Trim$(txtMachineType.Text)
   ElseIf mMode = Edit Then
      If Not UpdateProgRepair Then
         GoTo BEFORE_EXIT
      End If
      strID = mCArray.data(grdData.RowIndex(grdData.Row), CONST_PROG_REPAIR_CODE)
   End If

   If Not ListProgRepair Then
      GoTo BEFORE_EXIT
   End If

   Call SetFocusGrid(mMode, strID)

   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If

   Call SetMode(Me, mMode)
   Call SetLocalMode

   Call FillData

   Me.Enabled = True
   If grdData.Enabled Then
      grdData.SetFocus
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-C"
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   
   Call InitForm_Style(Me)
   Call InitGrid
   
   mMode = Initial
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   If Not ListProgRepair Then
      GoTo BEFORE_EXIT
   End If
   
   If mRecordCount > 0 Then
      mMode = Ready
      Call SetMode(Me, mMode)
      Call SetLocalMode
   End If
   
   Call FillData
   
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

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   If mMode = Initial Then
      txtMachineType.Locked = True
      txtMachineBrand.Locked = True
      txtNote.Locked = True
      chkStatus.Enabled = False

      txtMachineType.Text = ""
      txtMachineBrand.Text = ""
      txtNote.Text = ""
      chkStatus.value = 0

      txtCreateDate.Text = ""
      txtCreater.Text = ""
      txtUpdateDate.Text = ""
      txtUpdater.Text = ""

   ElseIf mMode = Ready Then
      txtMachineType.Locked = True
      txtMachineBrand.Locked = True
      txtNote.Locked = True
      chkStatus.Enabled = False

   ElseIf mMode = Add Then
      txtMachineType.Locked = False
      txtMachineBrand.Locked = False
      txtNote.Locked = False
      chkStatus.Enabled = True

      mUnitCode = ""
      txtMachineType.Text = ""
      txtMachineBrand.Text = ""
      txtNote.Text = ""
      chkStatus.value = 1

      txtCreateDate.Text = ""
      txtCreater.Text = ""
      txtUpdateDate.Text = ""
      txtUpdater.Text = ""

      txtMachineType.SetFocus

   ElseIf mMode = Edit Then
      txtMachineType.Locked = True
      txtMachineBrand.Locked = False
      txtNote.Locked = False
      chkStatus.Enabled = True

      txtUpdateDate.Text = ""
      txtUpdater.Text = ""

      txtMachineType.SetFocus

   End If
   
   txtMachineBrand.TabStop = Not txtMachineBrand.Locked
   txtMachineType.TabStop = Not txtMachineType.Locked
   txtNote.TabStop = Not txtNote.Locked
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   If grdData.Row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   txtMachineType.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_PROG_REPAIR_CODE)
   txtMachineBrand.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_PROG_REPAIR_NAME)

   txtNote.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_REMARK)
   If mCArray.data(grdData.RowIndex(grdData.Row), CONST_STATUS) = gOK Then
      chkStatus.value = 1
   Else
      chkStatus.value = 0
   End If

   txtCreateDate.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_CREATE_DATE)
   txtCreater.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_CREATE_USER)
   txtUpdateDate.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_UPDATE_DATE)
   txtUpdater.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_UPDATE_USER)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Function DeleteProgRepair() As Boolean
On Error GoTo ErrHandle

   Dim strServiceName As String
   Dim strRetMsg As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strID As String

   DeleteProgRepair = False
   
   strServiceName = "E4_DelProgRepair"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strID = mCArray.data(grdData.RowIndex(grdData.Row), CONST_PROG_REPAIR_CODE)
   If Not SASDAddVar(gSaSc, lngSin, "PROG_REPAIR_CODE", strID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   DeleteProgRepair = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteProgRepair")
   err.Raise gErrhandler.LastErrNo, "DeleteProgRepair", gErrhandler.LastErrMsg
End Function

Private Function ListProgRepair() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String

   ListProgRepair = False
   
   strServiceName = "E4_LstProgRepair"
   
   mCArray.Clear
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "1") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = val(gSaSc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To mRecordCount
   
      lngRow = i - 1

      pData(CONST_PROG_REPAIR_NUM) = i
      pData(CONST_PROG_REPAIR_CODE) = SASDGetValue_Array(gSaSc, lngSout, "PROG_REPAIR_CODE", lngRow)
      pData(CONST_PROG_REPAIR_NAME) = SASDGetValue_Array(gSaSc, lngSout, "PROG_REPAIR_NAME", lngRow)
      pData(CONST_REMARK) = SASDGetValue_Array(gSaSc, lngSout, "REMARK", lngRow)
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSaSc, lngSout, "CREATE_USER", lngRow)
      pData(CONST_CREATE_DATE) = UserDateToThai(SASDGetValue_Array(gSaSc, lngSout, "CREATE_DATETIME", lngRow))
      pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSaSc, lngSout, "UPDATE_USER", lngRow)
      pData(CONST_UPDATE_DATE) = UserDateToThai(SASDGetValue_Array(gSaSc, lngSout, "UPDATE_DATETIME", lngRow))
      
      pData(CONST_STATUS) = SASDGetValue_Array(gSaSc, lngSout, "STATUS", lngRow)
      
      If pData(CONST_STATUS) = "Y" Then
         pData(CONST_STATUS) = gOK
      ElseIf pData(CONST_STATUS) = "N" Then
         pData(CONST_STATUS) = gCANCEL
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   
   ListProgRepair = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListProgRepair")
   err.Raise gErrhandler.LastErrNo, "ListProgRepair", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim target As Long

   ValidateData = False
   target = grdData.Row
   
   If Len(Trim$(txtMachineType.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสความก้าวหน้าการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMachineType.Locked = False Then
         txtMachineType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMachineBrand.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อความก้าวหน้าการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMachineBrand.Locked = False Then
         txtMachineBrand.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mMode = Add Then
      For i = 0 To mCArray.ItemCount
         If mCArray.data(i, CONST_PROG_REPAIR_CODE) = Trim$(txtMachineType.Text) Then
            MsgBox GetMsg(Duplicate_Data, "รหัสความก้าวหน้าการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtMachineType.Enabled Then
               txtMachineType.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next i
      For i = 0 To mCArray.ItemCount
         If mCArray.data(i, CONST_PROG_REPAIR_NAME) = Trim$(txtMachineBrand.Text) Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อความก้าวหน้าการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtMachineBrand.Enabled Then
               txtMachineBrand.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next i
   Else
      For i = 0 To mCArray.ItemCount
         If i <> target Then
            If mCArray.data(i, CONST_PROG_REPAIR_CODE) = Trim$(txtMachineType.Text) Then
               MsgBox GetMsg(Duplicate_Data, "รหัสความก้าวหน้าการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtMachineType.Enabled Then
                  txtMachineType.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Next i
      For i = 0 To mCArray.ItemCount
         If i <> target Then
            If mCArray.data(i, CONST_PROG_REPAIR_NAME) = Trim$(txtMachineBrand.Text) Then
               MsgBox GetMsg(Duplicate_Data, "ชื่อความก้าวหน้าการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtMachineBrand.Enabled Then
                  txtMachineBrand.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Next i
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function InsertProgRepair() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strStatus As String

   InsertProgRepair = False
   
   strServiceName = "E4_InsProgRepair"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "PROG_REPAIR_CODE", Trim$(txtMachineType.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PROG_REPAIR_NAME", Trim$(txtMachineBrand.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtNote.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If chkStatus = 1 Then
      strStatus = "Y"
   Else
      strStatus = "N"
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", strStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   InsertProgRepair = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertProgRepair")
   err.Raise gErrhandler.LastErrNo, "InsertProgRepair", gErrhandler.LastErrMsg
End Function

Private Function UpdateProgRepair() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strStatus As String
   Dim strID As String

   UpdateProgRepair = False
   
   strServiceName = "E4_UpdProgRepair"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "PROG_REPAIR_CODE", Trim$(txtMachineType.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PROG_REPAIR_NAME", Trim$(txtMachineBrand.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtNote.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If chkStatus = 1 Then
      strStatus = "Y"
   Else
      strStatus = "N"
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", strStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSaSc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateProgRepair = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateProgRepair")
   err.Raise gErrhandler.LastErrNo, "UpdateProgRepair", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid(pLastMode As Enum_ScrMode, pID As String)
On Error GoTo ErrHandle

   Dim lngResult As Long

   If pLastMode = Add Then
      lngResult = mCArray.FindItem(CONST_PROG_REPAIR_CODE, pID)
   ElseIf pLastMode = Edit Then
      lngResult = mCArray.FindItem(CONST_PROG_REPAIR_CODE, pID)
   Else
      If pID > 0 Then
         lngResult = mCArray.FindItem(CONST_PROG_REPAIR_NUM, pID)
      End If
   End If
   
   If lngResult > 0 Then
      grdData.Row = lngResult
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสความก้าวหน้าการซ่อม", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อความก้าวหน้าการซ่อม", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้/ยกเลิก", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 2, jgexAlignCenter)
   
   m_TotalWidth = 12

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.ColumnFormat(CONST_PROG_REPAIR_NUM + 1) = cfNumber
   mCGridEx.ColumnFormat(CONST_PROG_REPAIR_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_PROG_REPAIR_NAME + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_REMARK + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_STATUS + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_CREATE_USER + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_CREATE_DATE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_UPDATE_USER + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_UPDATE_DATE + 1) = cfNone
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS416 = Nothing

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
