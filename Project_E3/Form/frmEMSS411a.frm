VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS411a 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS411a.frx":0000
   ClientHeight    =   6900
   ClientLeft      =   90
   ClientTop       =   2805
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
      Height          =   1755
      Left            =   120
      TabIndex        =   1
      Top             =   4620
      Width           =   11415
      Begin VB.CheckBox chkStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้"
         Height          =   255
         Left            =   9180
         TabIndex        =   5
         Top             =   180
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CommandButton cmdSysID 
         Caption         =   "..."
         Height          =   300
         Left            =   2400
         TabIndex        =   3
         Top             =   180
         Width           =   300
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   300
         Left            =   1980
         TabIndex        =   8
         Top             =   900
         Width           =   7695
         _ExtentX        =   13573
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
      Begin EMS.SmartTextBox txtCode 
         Height          =   315
         Left            =   1980
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   180
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   556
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
         Left            =   3660
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   180
         Width           =   3675
         _ExtentX        =   6482
         _ExtentY        =   556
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
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1320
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
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   1320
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
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   1320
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
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   1320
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
      Begin EMS.SmartTextBox txtSubCode 
         Height          =   315
         Left            =   1980
         TabIndex        =   6
         Top             =   540
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   3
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
      Begin EMS.SmartTextBox txtSubName 
         Height          =   315
         Left            =   3660
         TabIndex        =   7
         Top             =   540
         Width           =   6015
         _ExtentX        =   10610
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อระบบย่อย"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   2580
         TabIndex        =   26
         Top             =   540
         Width           =   1035
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสระบบย่อย"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   540
         TabIndex        =   25
         Top             =   540
         Width           =   1395
      End
      Begin VB.Label lblMachineType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสระบบ"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   540
         TabIndex        =   27
         Top             =   180
         Width           =   1395
      End
      Begin VB.Label lblMachineBrand 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อระบบ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   2580
         TabIndex        =   24
         Top             =   180
         Width           =   1035
      End
      Begin VB.Label lblNote 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   255
         Left            =   1080
         TabIndex        =   23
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
         TabIndex        =   22
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8280
         TabIndex        =   21
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2520
         TabIndex        =   20
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   1320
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
      Height          =   4455
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11445
      _ExtentX        =   20188
      _ExtentY        =   7858
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   11
      Column(1)       =   "frmEMSS411a.frx":0005
      Column(2)       =   "frmEMSS411a.frx":0129
      Column(3)       =   "frmEMSS411a.frx":0229
      Column(4)       =   "frmEMSS411a.frx":0329
      Column(5)       =   "frmEMSS411a.frx":0431
      Column(6)       =   "frmEMSS411a.frx":0539
      Column(7)       =   "frmEMSS411a.frx":0639
      Column(8)       =   "frmEMSS411a.frx":073D
      Column(9)       =   "frmEMSS411a.frx":083D
      Column(10)      =   "frmEMSS411a.frx":0941
      Column(11)      =   "frmEMSS411a.frx":0A45
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS411a.frx":0B51
      FormatStyle(2)  =   "frmEMSS411a.frx":0CAD
      FormatStyle(3)  =   "frmEMSS411a.frx":0D5D
      FormatStyle(4)  =   "frmEMSS411a.frx":0E11
      FormatStyle(5)  =   "frmEMSS411a.frx":0EE9
      FormatStyle(6)  =   "frmEMSS411a.frx":0FA1
      ImageCount      =   0
      PrinterProperties=   "frmEMSS411a.frx":1081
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
Attribute VB_Name = "frmEMSS411a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 14
Private Const CONST_NO = 0
Private Const CONST_RFS_CODE = 1
Private Const CONST_RFS_NAME = 2
Private Const CONST_EQS_CODE = 3
Private Const CONST_EQS_NAME = 4
Private Const CONST_REMARK = 5
Private Const CONST_STATUS = 6

Private Const CONST_CREATE_USER = 7
Private Const CONST_CREATE_DATE = 8
Private Const CONST_UPDATE_USER = 9
Private Const CONST_UPDATE_DATE = 10

Private Const CONST_EQS_ID = 11
Private Const CONST_RFS_ID = 12
Private Const CONST_STATUS_ID = 13

Private mRefID As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mRecordCount As Long
Private mMode As Enum_ScrMode

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS411A"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "กำหนดรหัสระบบย่อย"

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim lngRow As Long

   If MsgBox(GetMsg(Delete_Data_Confirm, "รหัสระบบ"), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   lngRow = grdData.RowIndex(grdData.Row)

   If Not DeleteEquipSystem Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListEquipSubSystem Then
      GoTo BEFORE_EXIT
   End If

   If mRecordCount > 0 Then
      mMode = Ready
      grdData.Row = lngRow
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   If cmdDelete.Enabled And cmdDelete.Visible Then
      cmdDelete.SetFocus
   End If
   
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSysID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectID
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSysID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectID()
On Error GoTo ErrHandle

   Dim strID As String
   Dim strCode As String
   Dim strName As String
   
   frmEMSS411s.EQ_SYSTEM_LEVEL = "1"
   frmEMSS411s.show vbModal
   strID = frmEMSS411s.EQ_ID
   strCode = frmEMSS411s.EQ_Code
   strName = frmEMSS411s.EQ_Name
   Unload frmEMSS411s
   If Len(strID) = 0 Or Len(strCode) = 0 Or Len(strName) = 0 Then
      GoTo BEFORE_EXIT
   End If
   mRefID = strID
   txtCode.Text = strCode
   txtName.Text = strName
   
   Me.Enabled = True
   If chkStatus.Enabled Then
      chkStatus.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectID")
   err.Raise gErrhandler.LastErrNo, "SelectID", gErrhandler.LastErrMsg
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   mMode = Add
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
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
   Exit Sub
ErrHandle:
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
      If Not InsertEquipSystem Then
         GoTo BEFORE_EXIT
      End If
      strID = Trim$(txtSubCode.Text)
   ElseIf mMode = Edit Then
      If Not UpdateEquipSystem Then
         GoTo BEFORE_EXIT
      End If
      strID = mCArray.data(grdData.RowIndex(grdData.Row), CONST_EQS_ID)
   End If
   
   If Not ListEquipSubSystem Then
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
   
   If Not ListEquipSubSystem Then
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

Private Function DeleteEquipSystem() As Boolean
On Error GoTo ErrHandle

   Dim strServiceName As String
   Dim strRetMsg As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strID As String

   DeleteEquipSystem = False
   
   strServiceName = "E4_DelEquipSystem"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strID = mCArray.data(grdData.RowIndex(grdData.Row), CONST_EQS_ID)
   If Not SASDAddVar(gSaSc, lngSin, "EQ_SYSTEM_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   DeleteEquipSystem = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteEquipSystem")
   err.Raise gErrhandler.LastErrNo, "DeleteEquipSystem", gErrhandler.LastErrMsg
End Function

Private Sub FillData()
On Error GoTo ErrHandle
   
   If grdData.Row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   mRefID = mCArray.data(grdData.RowIndex(grdData.Row), CONST_RFS_ID)
   txtCode.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_RFS_CODE)
   txtName.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_RFS_NAME)
   txtSubCode.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_EQS_CODE)
   txtSubName.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_EQS_NAME)

   txtRemark.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_REMARK)
   If mCArray.data(grdData.RowIndex(grdData.Row), CONST_STATUS_ID) = "Y" Then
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

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อระบบ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบย่อย", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อระบบย่อย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้/ยกเลิก", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQS_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RFS_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Y/N", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 14

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function InsertEquipSystem() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String

   InsertEquipSystem = False
   
   strServiceName = "E4_InsEquipSystem"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "REF_EQ_SYSTEM_ID", mRefID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "EQ_SYSTEM_LEVEL", "2") Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "EQ_SYSTEM_CODE", Trim$(txtSubCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "EQ_SYSTEM_NAME", Trim$(txtSubName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT
   End If
'   If Not SASDAddVar(gSASc, lngSin, "USER_LOGIN", gUserName) Then
'      GoTo BEFORE_EXIT
'   End If
   If chkStatus.value = 1 Then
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

   InsertEquipSystem = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertEquipSystem")
   err.Raise gErrhandler.LastErrNo, "InsertEquipSystem", gErrhandler.LastErrMsg
End Function


Private Function ListEquipSubSystem() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim strOrderBy As String

   ListEquipSubSystem = False
   
   strServiceName = "E4_LstEquipSubSystem"
   strOrderBy = "1"
   
   mCArray.Clear
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSaSc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = val(gSaSc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To mRecordCount
   
      lngRow = i - 1
      
      pData(CONST_NO) = CStr(i)
      pData(CONST_RFS_CODE) = SASDGetValue_Array(gSaSc, lngSout, "REF_SYSTEM_CODE", lngRow)
      pData(CONST_RFS_NAME) = SASDGetValue_Array(gSaSc, lngSout, "REF_SYSTEM_NAME", lngRow)
      pData(CONST_EQS_CODE) = SASDGetValue_Array(gSaSc, lngSout, "EQ_SYSTEM_CODE", lngRow)
      pData(CONST_EQS_NAME) = SASDGetValue_Array(gSaSc, lngSout, "EQ_SYSTEM_NAME", lngRow)
      pData(CONST_REMARK) = SASDGetValue_Array(gSaSc, lngSout, "REMARK", lngRow)
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSaSc, lngSout, "CREATE_USER", lngRow)
      pData(CONST_CREATE_DATE) = UserDateToThai(SASDGetValue_Array(gSaSc, lngSout, "CREATE_DATETIME", lngRow))
      pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSaSc, lngSout, "UPDATE_USER", lngRow)
      pData(CONST_UPDATE_DATE) = UserDateToThai(SASDGetValue_Array(gSaSc, lngSout, "UPDATE_DATETIME", lngRow))
      
      pData(CONST_RFS_ID) = SASDGetValue_Array(gSaSc, lngSout, "REF_SYSTEM_ID", lngRow)
      pData(CONST_EQS_ID) = SASDGetValue_Array(gSaSc, lngSout, "EQ_SYSTEM_ID", lngRow)
      pData(CONST_STATUS_ID) = SASDGetValue_Array(gSaSc, lngSout, "STATUS", lngRow)
      If pData(CONST_STATUS_ID) = "Y" Then
         pData(CONST_STATUS) = gOK
      Else
         pData(CONST_STATUS) = gCANCEL
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   
   ListEquipSubSystem = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListEquipSubSystem")
   err.Raise gErrhandler.LastErrNo, "ListEquipSubSystem", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid(pLastMode As Enum_ScrMode, pID As String)
On Error GoTo ErrHandle

   Dim lngResult As Long

   If pLastMode = Add Then
      lngResult = mCArray.FindItem(CONST_EQS_CODE, pID)
   ElseIf pLastMode = Edit Then
      lngResult = mCArray.FindItem(CONST_EQS_ID, pID)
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

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   Select Case mMode
      Case Add
         txtSubCode.Locked = False
         txtSubName.Locked = False
         txtRemark.Locked = False
         
         chkStatus.Enabled = True
         cmdSysID.Enabled = True
         Me.Enabled = True
         cmdSysID.SetFocus
         
         txtCode.Text = ""
         txtName.Text = ""
         txtSubCode.Text = ""
         txtSubName.Text = ""
         txtRemark.Text = ""
         chkStatus.value = 1
         
         txtCreateDate.Text = ""
         txtCreater.Text = ""
         txtUpdateDate.Text = ""
         txtUpdater.Text = ""
         
      Case Edit
         txtSubCode.Locked = False
         txtSubName.Locked = False
         txtRemark.Locked = False
         
         chkStatus.Enabled = True
         cmdSysID.Enabled = True
         Me.Enabled = True
         cmdSysID.SetFocus
         
         'txtUpdateDate.Text = ""
         'txtUpdater.Text = ""
         
      Case Initial
         txtSubCode.Locked = True
         txtSubName.Locked = True
         txtRemark.Locked = True
         
         chkStatus.Enabled = False
         cmdSysID.Enabled = False

         txtCode.Text = ""
         txtName.Text = ""
         txtSubCode.Text = ""
         txtSubName.Text = ""
         txtRemark.Text = ""
         chkStatus.value = 0

         txtCreateDate.Text = ""
         txtCreater.Text = ""
         txtUpdateDate.Text = ""
         txtUpdater.Text = ""
         
      Case Ready
         txtSubCode.Locked = True
         txtSubName.Locked = True
         txtRemark.Locked = True
         
         chkStatus.Enabled = False
         cmdSysID.Enabled = False
         
   End Select
   
   txtSubCode.TabStop = Not txtSubCode.Locked
   txtSubName.TabStop = Not txtSubName.Locked
   txtRemark.TabStop = Not txtRemark.Locked

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub


Private Function UpdateEquipSystem() As Boolean
On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strID As String
   Dim strStatus As String

   UpdateEquipSystem = False
   
   strServiceName = "E4_UpdEquipSystem"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strID = mCArray.data(grdData.RowIndex(grdData.Row), CONST_EQS_ID)
   If Not SASDAddVar(gSaSc, lngSin, "EQ_SYSTEM_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REF_EQ_SYSTEM_ID", mRefID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "EQ_SYSTEM_LEVEL", "2") Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "EQ_SYSTEM_CODE", Trim$(txtSubCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "EQ_SYSTEM_NAME", Trim$(txtSubName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT
   End If
'   If Not SASDAddVar(gSASc, lngSin, "USER_LOGIN", gUserName) Then
'      GoTo BEFORE_EXIT
'   End If
   If chkStatus.value = 1 Then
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
   
   UpdateEquipSystem = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateEquipSystem")
   err.Raise gErrhandler.LastErrNo, "UpdateEquipSystem", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim target As Long

   ValidateData = False
   target = grdData.Row
   
   If Len(txtCode.Text) = 0 Or Len(mRefID) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cmdSysID.Enabled Then
         cmdSysID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtSubCode.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสระบบย่อย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtSubCode.Enabled Then
         txtSubCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Len(txtSubName.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อระบบย่อย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtSubName.Enabled Then
         txtSubName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If mMode = Add Then
      For i = 0 To mCArray.ItemCount
         If mCArray.data(i, CONST_EQS_CODE) = Trim$(txtSubCode.Text) Then
            MsgBox GetMsg(Duplicate_Data, "รหัสระบบย่อย"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtSubCode.Enabled Then
               txtSubCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next i
      For i = 0 To mCArray.ItemCount
         If mCArray.data(i, CONST_EQS_NAME) = Trim$(txtSubName.Text) Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อระบบย่อย"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtSubName.Enabled Then
               txtSubName.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next i
   Else
      For i = 0 To mCArray.ItemCount
         If i <> target Then
            If mCArray.data(i, CONST_EQS_CODE) = Trim$(txtSubCode.Text) Then
               MsgBox GetMsg(Duplicate_Data, "รหัสระบบย่อย"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtSubCode.Enabled Then
                  txtSubCode.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Next i
      For i = 0 To mCArray.ItemCount
         If i <> target Then
            If mCArray.data(i, CONST_EQS_NAME) = Trim$(txtSubName.Text) Then
               MsgBox GetMsg(Duplicate_Data, "ชื่อระบบย่อย"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtSubName.Enabled Then
                  txtSubName.SetFocus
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set frmEMSS411a = Nothing
   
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

   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
