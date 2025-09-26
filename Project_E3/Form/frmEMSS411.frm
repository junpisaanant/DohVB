VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS411 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS411.frx":0000
   ClientHeight    =   6900
   ClientLeft      =   2640
   ClientTop       =   2745
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   5475
      TabIndex        =   24
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdSubSystem 
      Caption         =   "กำหนดรหัสระบบย่อย"
      Height          =   300
      Left            =   3540
      TabIndex        =   9
      Top             =   6480
      Width           =   1875
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   120
      TabIndex        =   1
      Top             =   4200
      Width           =   11415
      Begin VB.CheckBox chkStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้"
         Height          =   255
         Left            =   2880
         TabIndex        =   5
         Top             =   1260
         Value           =   1  'Checked
         Width           =   615
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   300
         Left            =   2880
         TabIndex        =   4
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
      Begin EMS.SmartTextBox txtCode 
         Height          =   315
         Left            =   2880
         TabIndex        =   2
         Top             =   180
         Width           =   525
         _ExtentX        =   926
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
      Begin EMS.SmartTextBox txtName 
         Height          =   315
         Left            =   2880
         TabIndex        =   3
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
         TabIndex        =   13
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
         TabIndex        =   14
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
         TabIndex        =   15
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
         TabIndex        =   16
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
         Caption         =   "รหัสระบบ"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   1440
         TabIndex        =   23
         Top             =   180
         Width           =   1395
      End
      Begin VB.Label lblMachineBrand 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อระบบ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1800
         TabIndex        =   22
         Top             =   540
         Width           =   1035
      End
      Begin VB.Label lblNote 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   255
         Left            =   1980
         TabIndex        =   21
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
         TabIndex        =   20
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
         TabIndex        =   19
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
         TabIndex        =   18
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
         TabIndex        =   17
         Top             =   1740
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10440
      TabIndex        =   11
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9300
      TabIndex        =   10
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   8
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   7
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   6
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
      Column(1)       =   "frmEMSS411.frx":0005
      Column(2)       =   "frmEMSS411.frx":0129
      Column(3)       =   "frmEMSS411.frx":0221
      Column(4)       =   "frmEMSS411.frx":0321
      Column(5)       =   "frmEMSS411.frx":0421
      Column(6)       =   "frmEMSS411.frx":0525
      Column(7)       =   "frmEMSS411.frx":0625
      Column(8)       =   "frmEMSS411.frx":0729
      Column(9)       =   "frmEMSS411.frx":082D
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS411.frx":0939
      FormatStyle(2)  =   "frmEMSS411.frx":0A95
      FormatStyle(3)  =   "frmEMSS411.frx":0B45
      FormatStyle(4)  =   "frmEMSS411.frx":0BF9
      FormatStyle(5)  =   "frmEMSS411.frx":0CD1
      FormatStyle(6)  =   "frmEMSS411.frx":0D89
      ImageCount      =   0
      PrinterProperties=   "frmEMSS411.frx":0E69
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   12
      Top             =   6480
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS411"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 11
Private Const CONST_EQS_NO = 0
Private Const CONST_EQS_CODE = 1
Private Const CONST_EQS_NAME = 2
Private Const CONST_REMARK = 3
Private Const CONST_STATUS = 4

Private Const CONST_CREATE_USER = 5
Private Const CONST_CREATE_DATE = 6
Private Const CONST_UPDATE_USER = 7
Private Const CONST_UPDATE_DATE = 8

Private Const CONST_EQS_ID = 9
Private Const CONST_STATUS_ID = 10

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mRecordCount As Long
Private mMode As Enum_ScrMode

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS411"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "กำหนดรหัสระบบ"

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim lngRow As Long
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รหัสระบบ"), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   lngRow = grdData.RowIndex(grdData.row)

   If Not DeleteEquipSystem Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListEquipSystem Then
      GoTo BEFORE_EXIT
   End If

   If mRecordCount > 0 Then
      mMode = Ready
      grdData.row = lngRow
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   If cmdDelete.enabled And cmdDelete.Visible Then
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

Private Function DeleteEquipSystem() As Boolean
On Error GoTo ErrHandle

   Dim strServiceName As String
   Dim strRetMsg As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strID As String

   DeleteEquipSystem = False
   
   strServiceName = "E4_DelEquipSystem"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strID = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQS_ID)
   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   DeleteEquipSystem = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteEquipSystem")
   err.Raise gErrhandler.LastErrNo, "DeleteEquipSystem", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim errcode As Long

   If Not PrintReport(errcode) Then GoTo BEFORE_EXIT

   'Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function PrintReport(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As Object
Dim pVsp As SVSP
Dim pSuccess As Boolean
   PrintReport = False
   Load frmPreview
   Set clsReport = New clsRptEMSF411
   Set pVsp = frmPreview.mSVSP
   clsReport.LET_VSP = pVsp
   pSuccess = clsReport.PrintReport
   If pSuccess Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   Else
      If Not frmPreview Is Nothing Then
         Unload frmPreview
      End If
   End If
   PrintReport = True
   

'Dim clsReport As clsReport
'
'   PrintReport = False
'
'   Set clsReport = New clsRptEMSF411
'   Load frmPreview
'   Set clsReport.VSPrinter = frmPreview.mSVSP
'
'
'   If Not clsReport.Prints(errcode) Then GoTo BEFORE_EXIT
'
'   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function


Private Sub cmdSubSystem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS411a, , True)
   frmEMSS411a.grdData.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSubSystem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mMode = Add
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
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

   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Call FillData
   
   Me.enabled = True
   If grdData.enabled Then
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
      strID = Trim$(txtCode.Text)
   ElseIf mMode = Edit Then
      If Not UpdateEquipSystem Then
         GoTo BEFORE_EXIT
      End If
      strID = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQS_ID)
   End If
   
   If Not ListEquipSystem Then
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
   
   Me.enabled = True
   If grdData.enabled Then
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

Private Function UpdateEquipSystem() As Boolean
On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strID As String
   Dim strStatus As String

   UpdateEquipSystem = False
   
   strServiceName = "E4_UpdEquipSystem"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strID = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQS_ID)
   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_LEVEL", "1") Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_CODE", Trim$(txtCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_NAME", Trim$(txtName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_LOGIN", gUserName) Then
      GoTo BEFORE_EXIT
   End If
   If chkStatus.value = 1 Then
      strStatus = "Y"
   Else
      strStatus = "N"
   End If
   If Not SASDAddVar(gSASc, lngSin, "STATUS", strStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateEquipSystem = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateEquipSystem")
   err.Raise gErrhandler.LastErrNo, "UpdateEquipSystem", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim target As Long

   ValidateData = False
   target = grdData.row
   
   If Len(txtCode.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtCode.enabled Then
         txtCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Len(txtName.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtName.enabled Then
         txtName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mMode = Add Then
      For i = 0 To mCArray.ItemCount
         If mCArray.data(i, CONST_EQS_CODE) = Trim$(txtCode.Text) Then
            MsgBox GetMsg(Duplicate_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.enabled = True
            If txtCode.enabled Then
               txtCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next i
      For i = 0 To mCArray.ItemCount
         If mCArray.data(i, CONST_EQS_NAME) = Trim$(txtName.Text) Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.enabled = True
            If txtName.enabled Then
               txtName.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next i
   Else
      For i = 0 To mCArray.ItemCount
         If i <> target Then
            If mCArray.data(i, CONST_EQS_CODE) = Trim$(txtCode.Text) Then
               MsgBox GetMsg(Duplicate_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.enabled = True
               If txtCode.enabled Then
                  txtCode.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Next i
      For i = 0 To mCArray.ItemCount
         If i <> target Then
            If mCArray.data(i, CONST_EQS_NAME) = Trim$(txtName.Text) Then
               MsgBox GetMsg(Duplicate_Data, "ชื่อระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.enabled = True
               If txtName.enabled Then
                  txtName.SetFocus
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

Private Function InsertEquipSystem() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String

   InsertEquipSystem = False
   
   strServiceName = "E4_InsEquipSystem"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_LEVEL", "1") Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_CODE", Trim$(txtCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_NAME", Trim$(txtName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_LOGIN", gUserName) Then
      GoTo BEFORE_EXIT
   End If
   
   If chkStatus.value = 1 Then
      strStatus = "Y"
   Else
      strStatus = "N"
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "STATUS", strStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   InsertEquipSystem = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertEquipSystem")
   err.Raise gErrhandler.LastErrNo, "InsertEquipSystem", gErrhandler.LastErrMsg
End Function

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
   cmdPrint.tag = "PRINT"
   cmdSubSystem.tag = "EMSS411A-C"
   
   Call InitForm_Style(Me)
   Call InitGrid
   
   mMode = Initial
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   If Not ListEquipSystem Then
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

Private Function ListEquipSystem() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim strOrderBy As String

   ListEquipSystem = False
   
   strServiceName = "E4_LstEquipSystem"
   strOrderBy = "1"
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_LEVEL", "1") Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORDER_BY", "1") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To mRecordCount
   
      lngRow = i - 1
      
      pData(CONST_EQS_NO) = CStr(i)
      pData(CONST_EQS_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE", lngRow)
      pData(CONST_EQS_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_NAME", lngRow)
      pData(CONST_REMARK) = SASDGetValue_Array(gSASc, lngSout, "REMARK", lngRow)
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER", lngRow)
      pData(CONST_CREATE_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "CREATE_DATETIME", lngRow))
      pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_USER", lngRow)
      pData(CONST_UPDATE_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "UPDATE_DATETIME", lngRow))
      
      pData(CONST_EQS_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID", lngRow)
      pData(CONST_STATUS_ID) = SASDGetValue_Array(gSASc, lngSout, "STATUS", lngRow)
      If pData(CONST_STATUS_ID) = "Y" Then
         pData(CONST_STATUS) = gOK
      Else
         pData(CONST_STATUS) = gCancel
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   
   ListEquipSystem = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListEquipSystem")
   err.Raise gErrhandler.LastErrNo, "ListEquipSystem", gErrhandler.LastErrMsg
End Function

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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้/ยกเลิก", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Y/N", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 10

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.ColumnFormat(CONST_EQS_NO + 1) = cfNumber
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   Select Case mMode
      Case Add
         txtCode.Locked = False
         txtName.Locked = False
         txtRemark.Locked = False
         
         chkStatus.enabled = True
         cmdSubSystem.enabled = False
         cmdSubSystem.Visible = False
         Me.enabled = True
         txtCode.SetFocus
         
         txtCode.Text = ""
         txtName.Text = ""
         txtRemark.Text = ""
         chkStatus.value = 1
         
         txtCreateDate.Text = ""
         txtCreater.Text = ""
         txtUpdateDate.Text = ""
         txtUpdater.Text = ""
         
      Case Edit
         txtCode.Locked = False
         txtName.Locked = False
         txtRemark.Locked = False
         
         chkStatus.enabled = True
         cmdSubSystem.enabled = False
         cmdSubSystem.Visible = False
         Me.enabled = True
         txtCode.SetFocus

         'txtUpdateDate.Text = ""
         'txtUpdater.Text = ""
         
      Case Initial
         txtCode.Locked = True
         txtName.Locked = True
         txtRemark.Locked = True
         
         chkStatus.enabled = False
         cmdSubSystem.enabled = False
         cmdSubSystem.Visible = False
         
         txtCode.Text = ""
         txtName.Text = ""
         txtRemark.Text = ""
         chkStatus.value = 0
         
         txtCreateDate.Text = ""
         txtCreater.Text = ""
         txtUpdateDate.Text = ""
         txtUpdater.Text = ""

      Case Ready
         txtCode.Locked = True
         txtName.Locked = True
         txtRemark.Locked = True
         
         chkStatus.enabled = False
         cmdSubSystem.enabled = cBoolTag(cmdSubSystem.tag)
         cmdSubSystem.Visible = True
         cmdPrint.enabled = cBoolTag(cmdPrint.tag)
         
   End Select
   
   txtCode.TabStop = Not txtCode.Locked
   txtName.TabStop = Not txtName.Locked
   txtRemark.TabStop = Not txtRemark.Locked

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid(pLastMode As Enum_ScrMode, pID As String)
On Error GoTo ErrHandle

   Dim lngResult As Long

   If pLastMode = Add Then
      lngResult = mCArray.FindItem(CONST_EQS_CODE, pID)
   ElseIf pLastMode = Edit Then
      lngResult = mCArray.FindItem(CONST_EQS_ID, pID)
   End If
   
   If lngResult > 0 Then
      grdData.row = lngResult
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   txtCode.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQS_CODE)
   txtName.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQS_NAME)
   
   txtRemark.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_REMARK)
   If mCArray.data(grdData.RowIndex(grdData.row), CONST_STATUS_ID) = "Y" Then
      chkStatus.value = 1
   Else
      chkStatus.value = 0
   End If
   
   txtCreateDate.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_CREATE_DATE)
   txtCreater.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_CREATE_USER)
   txtUpdateDate.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_UPDATE_DATE)
   txtUpdater.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_UPDATE_USER)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS411 = Nothing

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

Private Sub txtReMark_GotFocus()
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
