VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS414 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "&H00E0E0E0&"
   ClientHeight    =   7050
   ClientLeft      =   300
   ClientTop       =   2895
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame3"
      Height          =   795
      Left            =   0
      TabIndex        =   19
      Top             =   0
      Width           =   11655
      Begin VB.ComboBox cboModelType 
         Height          =   315
         ItemData        =   "frmEMSS414.frx":0000
         Left            =   8730
         List            =   "frmEMSS414.frx":0002
         TabIndex        =   3
         Top             =   60
         Width           =   2835
      End
      Begin VB.CommandButton cmdModelID 
         Caption         =   "..."
         Height          =   300
         Left            =   2640
         TabIndex        =   1
         Top             =   60
         Width           =   300
      End
      Begin EMS.SmartTextBox txtModel_Name 
         Height          =   315
         Left            =   3300
         TabIndex        =   2
         Top             =   60
         Width           =   3915
         _ExtentX        =   6906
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1980
         TabIndex        =   4
         Top             =   420
         Width           =   5235
         _ExtentX        =   9234
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtModel_Code 
         Height          =   315
         Left            =   1980
         TabIndex        =   0
         Top             =   60
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   10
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   3000
         TabIndex        =   23
         Top             =   60
         Width           =   255
      End
      Begin VB.Label lblTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิดเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7440
         TabIndex        =   22
         Top             =   60
         Width           =   1245
      End
      Begin VB.Label lblModelID 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสรูปแบบค่าถ่วงน้ำหนัก"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   60
         TabIndex        =   21
         Top             =   60
         Width           =   1875
      End
      Begin VB.Label lblMan1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   255
         Left            =   1080
         TabIndex        =   20
         Top             =   420
         Width           =   855
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   5715
      Left            =   60
      TabIndex        =   13
      Top             =   840
      Width           =   11535
      Begin VB.Frame fraEvent 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   1005
         Left            =   30
         TabIndex        =   26
         Top             =   4620
         Width           =   6375
         Begin VB.CommandButton cmdPrint 
            Caption         =   "พิมพ์"
            Height          =   300
            Left            =   1320
            TabIndex        =   33
            Top             =   600
            Width           =   1100
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   300
            Left            =   150
            TabIndex        =   32
            Top             =   600
            Width           =   1100
         End
         Begin VB.CommandButton cmdCancel 
            Caption         =   "ยกเลิก"
            Height          =   300
            Left            =   5220
            TabIndex        =   31
            Top             =   150
            Width           =   1100
         End
         Begin VB.CommandButton cmdSave 
            Caption         =   "บันทึก"
            Height          =   300
            Left            =   4050
            TabIndex        =   30
            Top             =   150
            Width           =   1100
         End
         Begin VB.CommandButton cmdDelete 
            Caption         =   "ลบ"
            Height          =   300
            Left            =   2490
            TabIndex        =   29
            Top             =   150
            Width           =   1100
         End
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไข"
            Height          =   300
            Left            =   1320
            TabIndex        =   28
            Top             =   150
            Width           =   1100
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "เพิ่ม"
            Height          =   300
            Left            =   150
            TabIndex        =   27
            Top             =   150
            Width           =   1100
         End
      End
      Begin VB.CommandButton cmdExit 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ออก"
         Height          =   300
         Left            =   10350
         TabIndex        =   25
         Top             =   5220
         Width           =   1100
      End
      Begin VB.Frame fraMachineType 
         BackColor       =   &H00FFFFFF&
         Height          =   4935
         Left            =   6450
         TabIndex        =   24
         Top             =   270
         Width           =   4995
         Begin VB.CommandButton cmdMTDel 
            Caption         =   "ลบรหัส"
            Height          =   300
            Left            =   2670
            TabIndex        =   8
            Top             =   4470
            Width           =   1100
         End
         Begin VB.CommandButton cmdMTAdd 
            Caption         =   "เพิ่มรหัส"
            Height          =   300
            Left            =   1380
            TabIndex        =   7
            Top             =   4470
            Width           =   1100
         End
         Begin GridEX20.GridEX grdData2 
            Height          =   3990
            Left            =   180
            TabIndex        =   6
            Top             =   180
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   7038
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   3
            Column(1)       =   "frmEMSS414.frx":0004
            Column(2)       =   "frmEMSS414.frx":0128
            Column(3)       =   "frmEMSS414.frx":0234
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS414.frx":032C
            FormatStyle(2)  =   "frmEMSS414.frx":0488
            FormatStyle(3)  =   "frmEMSS414.frx":0538
            FormatStyle(4)  =   "frmEMSS414.frx":05EC
            FormatStyle(5)  =   "frmEMSS414.frx":06C4
            FormatStyle(6)  =   "frmEMSS414.frx":077C
            ImageCount      =   0
            PrinterProperties=   "frmEMSS414.frx":085C
         End
      End
      Begin VB.Frame fraGrdData 
         BackColor       =   &H00FFFFFF&
         Height          =   4395
         Left            =   180
         TabIndex        =   18
         Top             =   240
         Width           =   6165
         Begin GridEX20.GridEX grdData1 
            Height          =   3990
            Left            =   900
            TabIndex        =   5
            Top             =   240
            Width           =   4275
            _ExtentX        =   7541
            _ExtentY        =   7038
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS414.frx":0A34
            FormatStyle(2)  =   "frmEMSS414.frx":0B90
            FormatStyle(3)  =   "frmEMSS414.frx":0C40
            FormatStyle(4)  =   "frmEMSS414.frx":0CF4
            FormatStyle(5)  =   "frmEMSS414.frx":0DCC
            FormatStyle(6)  =   "frmEMSS414.frx":0E84
            ImageCount      =   0
            PrinterProperties=   "frmEMSS414.frx":0F64
         End
      End
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   9840
      TabIndex        =   12
      Top             =   6630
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
      Left            =   6840
      TabIndex        =   11
      Top             =   6630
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
      Left            =   3840
      TabIndex        =   10
      Top             =   6630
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
      TabIndex        =   9
      Top             =   6630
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
   Begin VB.Label lblCreater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้สร้าง"
      Height          =   255
      Left            =   180
      TabIndex        =   17
      Top             =   6630
      Width           =   495
   End
   Begin VB.Label lblCreateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   255
      Left            =   3060
      TabIndex        =   16
      Top             =   6630
      Width           =   735
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   255
      Left            =   8820
      TabIndex        =   15
      Top             =   6630
      Width           =   975
   End
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   255
      Left            =   6060
      TabIndex        =   14
      Top             =   6630
      Width           =   735
   End
End
Attribute VB_Name = "frmEMSS414"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const CONST_COL_GRDDATA1_COUNT = 4
Private Const CONST_EQ_GRDDATA1_SYSTEM_ID = 0
Private Const CONST_EQ_GRDDATA1_SYSTEM_CODE = 1
Private Const CONST_EQ_GRDDATA1_SYSTEM_NAME = 2
Private Const CONST_GRDDATA1_WEIGHT = 3

Private Const CONST_COL_GRDDATA2_COUNT = 3
Private Const CONST_EQ_GRDDATA2_NO = 0
Private Const CONST_EQ_GRDDATA2_EQ_TYPE_CODE = 1
Private Const CONST_EQ_GRDDATA2_EQ_TYPE_NAME = 2

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS414"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "รูปแบบค่าถ่วงน้ำหนักสภาพเครื่องจักรกลตามระบบ"

Private mCArray1 As CgrdArray
Private mCGridEx1 As CGridEX
Private mCArray2 As CgrdArray
Private mCGridEx2 As CGridEX

Private MODEL_WEIGHT_ID As String
Private SP_ID As String

Private mMode As Enum_ScrMode
Private mMode2 As Enum_ScrMode

Dim mavarData() As Variant
Dim mavarData2() As Variant

Dim mRowCount As Long
Dim mRowCount2 As Long

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, lblModelID.Caption), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteModelWeight Then GoTo BEFORE_EXIT
   mMode = Initial
   Call SetMode(Me, mMode)
   Call SetLocalMode

   Call mCArray1.Clear
   Call mCGridEx1.DataClear
   Call mCGridEx1.Rebind
   
   Call mCArray2.Clear
   Call mCGridEx2.DataClear
   Call mCGridEx2.Rebind
   
   txtModel_Code.Text = ""
   mLock.UnlockUI
   If txtModel_Code.enabled Then txtModel_Code.SetFocus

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

Private Sub cmdMTAdd_Click()
On Error GoTo ErrHandle

   frmEMSS414b.MODEL_CODE = Trim$(txtModel_Code.Text)
   frmEMSS414b.FormCall = Me
   frmEMSS414b.SERVICE_OPTION = "1"
   frmEMSS414b.MODEL_WEIGHT_ID = MODEL_WEIGHT_ID
   frmEMSS414b.show vbModal
   Call RefreshGridNo2
   
   If mCArray2.ItemCount > 0 Then
      cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
      cmdMTDel.enabled = cBoolTag(cmdMTDel.tag)
   Else
      cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
      cmdMTDel.enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMTAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMTDel_Click()
On Error GoTo ErrHandle

   frmEMSS414c.MODEL_CODE = Trim$(txtModel_Code.Text)
   frmEMSS414c.FormCall = Me
   frmEMSS414c.SERVICE_OPTION = "2"
   frmEMSS414c.MODEL_WEIGHT_ID = MODEL_WEIGHT_ID
   frmEMSS414c.show vbModal
   Call RefreshGridNo2
   
   If mCArray2.ItemCount > 0 Then
      cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
      cmdMTDel.enabled = cBoolTag(cmdMTDel.tag)
   Else
      cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
      cmdMTDel.enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMTDel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdModelID_Click()
On Error GoTo ErrHandle
Dim Frm As frmEMSS414s
Dim MODEL_CODE As String

   Screen.MousePointer = vbHourglass
   Set Frm = New frmEMSS414s
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      txtModel_Code.Text = Frm.MODEL_CODE
      MODEL_CODE = Trim$(txtModel_Code.Text)
      Call LoadMasterSystem
      If Not LoadData(MODEL_CODE) Then
         Call ClearAllData
         mMode = Initial
         Call SetMode(Me, mMode)
         Call RecentUse(0)
         GoTo BEFORE_EXIT:
      End If
      mMode = Ready
      Call SetMode(Me, mMode)
      Call SetLocalMode
      If mCArray2.ItemCount > 0 Then
         cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
         cmdMTDel.enabled = cBoolTag(cmdMTDel.tag)
      Else
         cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
         cmdMTDel.enabled = False
      End If
   End If
   Unload Frm
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdModelID_Click")
   err.Raise gErrhandler.LastErrNo, "cmdModelID_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim mClsReport As clsReport
Dim Errcode As Long
Dim sSPID As String

   Set mClsReport = New clsRptEMSF414
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP

   '===== Service Parameter ==========
   Call mClsReport.AddParam(Trim$(txtModel_Code.Text), "MODEL_CODE")
      
   If Not mClsReport.Previews(Errcode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)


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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim Frm As frmEMSS414s
Dim MODEL_CODE As String

   Screen.MousePointer = vbHourglass
   Set Frm = New frmEMSS414s
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      txtModel_Code.Text = Frm.MODEL_CODE
      MODEL_CODE = Trim$(txtModel_Code.Text)
      Call LoadMasterSystem
      If Not LoadData(MODEL_CODE) Then
         Call ClearAllData
         mMode = Initial
         Call SetMode(Me, mMode)
         Call RecentUse(0)
         GoTo BEFORE_EXIT:
      End If
      mMode = Ready
      Call SetMode(Me, mMode)
      Call SetLocalMode
      If mCArray2.ItemCount > 0 Then
         cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
         cmdMTDel.enabled = cBoolTag(cmdMTDel.tag)
      Else
         cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
         cmdMTDel.enabled = False
      End If
   End If
   Unload Frm
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   err.Raise gErrhandler.LastErrNo, "cmdSearch_Click", gErrhandler.LastErrMsg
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
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.enabled = cBoolTag(cmdEdit.tag)
         cmdAdd.Visible = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
         cmdSearch.Visible = True
         cmdPrint.Visible = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
      
         cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
         cmdMTDel.enabled = cBoolTag(cmdMTDel.tag)
      
      Case Enum_ScrMode.Add
         cmdAdd.enabled = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         
         cmdMTAdd.enabled = False
         cmdMTDel.enabled = False
         
      Case Enum_ScrMode.Edit
         cmdAdd.Visible = False
         cmdEdit.enabled = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
   
         cmdMTAdd.enabled = False
         cmdMTDel.enabled = False
   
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
   Call ClearSubData
   Call LoadMasterSystem
   mCGridEx1.Rebind
   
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
Dim MODEL_CODE As String

   If mMode = Add Then
      mMode = Initial
      Call SetMode(Me, mMode)
      Call SetLocalMode
      Call ClearAllData
      
      Me.enabled = True
      If txtModel_Code.enabled Then
         txtModel_Code.SetFocus
      End If
   Else
      MODEL_CODE = Trim$(txtModel_Code.Text)
      Call LoadData(MODEL_CODE)
      mMode = Ready
      Call SetMode(Me, mMode)
      Call SetLocalMode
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
   err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateMainData Then
      GoTo BEFORE_EXIT:
   End If

   If Not ValidateGridData Then
      GoTo BEFORE_EXIT:
   End If
   
   If mMode = Add Then
      If Not InsertModelWeight Then
         GoTo BEFORE_EXIT
      End If
'      Call GetModel_Weight_id(txtModel_Code.Text)
   ElseIf mMode = Edit Then
      If Not UpdateModelWeight Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not LoadData(Trim$(txtModel_Code.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   mMode = Ready
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Call mCGridEx1.Prompt_Clear
   Call mCGridEx1.Rebind
   grdData1.ColumnAutoResize = True
   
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
   cmdModelID.tag = "SEARCH"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdMTAdd.tag = "ADD-MAP"
   cmdMTDel.tag = "DELETE-MAP"
   
   Call InitForm_Style(Me)
   Call InitGrid1
   Call InitGrid2
   Call LoadMasterSystem
   grdData1.ItemCount = 0
   
   mMode = Initial
   mMode2 = Initial
   Call SetMode(Me, mMode)
   Call SetLocalMode
   Call SetMode2
   
   cboModelType.Clear
   cboModelType.AddItem SP_DESC1
   cboModelType.ItemData(cboModelType.NewIndex) = 1
   
   cboModelType.AddItem SP_DESC2
   cboModelType.ItemData(cboModelType.NewIndex) = 2
   
   cboModelType.AddItem SP_DESC3
   cboModelType.ItemData(cboModelType.NewIndex) = 3
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid1()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx1 = New CGridEX
   Set mCArray1 = New CgrdArray

   Call Grid_Init_Default(grdData1, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "IDระบบ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อระบบ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditModeOn, "ค่าถ่วงน้ำหนัก", 3, jgexAlignLeft)

   m_TotalWidth = 10

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth)
   Call mCArray1.init(CONST_COL_GRDDATA1_COUNT)
   Call mCGridEx1.InitObject(grdData1, mCArray1, , False)

   mCGridEx1.ColumnFormat(CONST_EQ_GRDDATA1_SYSTEM_ID + 1) = cfNone
   mCGridEx1.ColumnFormat(CONST_EQ_GRDDATA1_SYSTEM_CODE + 1) = cfNone
   mCGridEx1.ColumnFormat(CONST_EQ_GRDDATA1_SYSTEM_NAME + 1) = cfNone
   mCGridEx1.ColumnFormat(CONST_GRDDATA1_WEIGHT + 1) = cfNumberFloat

   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = False
   grdData1.ColumnAutoResize = True
   grdData1.Columns(CONST_GRDDATA1_WEIGHT + 1).MaxLength = 6
   Call mCGridEx1.Prompt_Add(CONST_GRDDATA1_WEIGHT + 1)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid1")
   err.Raise gErrhandler.LastErrNo, "InitGrid1", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid2()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx2 = New CGridEX
   Set mCArray2 = New CgrdArray

   Call Grid_Init_Default(grdData2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 5, jgexAlignLeft)

   m_TotalWidth = 10

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)
   Call mCArray2.init(CONST_COL_GRDDATA2_COUNT)
   Call mCGridEx2.InitObject(grdData2, mCArray2, , False)

   mCGridEx2.ColumnFormat(CONST_EQ_GRDDATA2_NO + 1) = cfNone
   mCGridEx2.ColumnFormat(CONST_EQ_GRDDATA2_EQ_TYPE_CODE + 1) = cfNone
   mCGridEx2.ColumnFormat(CONST_EQ_GRDDATA2_EQ_TYPE_NAME + 1) = cfNone

   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = True
   grdData2.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2")
   err.Raise gErrhandler.LastErrNo, "InitGrid2", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   If mMode = Add Then
      txtModel_Code.Text = ""
      txtModel_Name.Text = ""
      txtRemark.Text = ""
      cboModelType.listindex = -1

      txtModel_Code.enabled = True
      cmdModelID.enabled = False
      txtModel_Name.enabled = True
      txtRemark.enabled = True
      cboModelType.enabled = True
      
      Me.enabled = True
      If txtModel_Code.enabled Then
         txtModel_Code.SetFocus
      End If

      txtModel_Name.TabStop = True
      txtRemark.TabStop = True

      Call RecentUse(1)
      Call mCGridEx1.Prompt_Add(CONST_GRDDATA1_WEIGHT + 1)
      Call mCGridEx1.Rebind
      grdData1.ColumnAutoResize = True

   ElseIf mMode = Edit Then
      
      txtModel_Code.enabled = False
      txtModel_Name.enabled = True
      txtRemark.enabled = True
      cboModelType.enabled = False
      cmdModelID.enabled = False
      
      txtModel_Code.TabStop = False
      txtModel_Name.TabStop = True
      txtRemark.TabStop = True

      Call RecentUse(1)
      Call mCGridEx1.Prompt_Add(CONST_GRDDATA1_WEIGHT + 1)
      Call mCGridEx1.Rebind
      grdData1.ColumnAutoResize = True

   ElseIf mMode = Initial Then
      txtModel_Code.Text = ""
      txtModel_Name.Text = ""
      txtRemark.Text = ""
      cboModelType.listindex = -1
      cmdModelID.enabled = cBoolTag(cmdModelID.tag)
   
      txtModel_Code.enabled = True
      txtModel_Name.enabled = False
      txtRemark.enabled = False
      cboModelType.enabled = False

      txtModel_Code.TabStop = True
      txtModel_Name.TabStop = False
      txtRemark.TabStop = False
      Call mCGridEx1.Prompt_Clear
      Call RecentUse(0)

   ElseIf mMode = Ready Then
      txtModel_Code.enabled = True
      txtModel_Name.enabled = False
      txtRemark.enabled = False
      cboModelType.enabled = False
      cmdModelID.enabled = cBoolTag(cmdModelID.tag)

      txtModel_Code.TabStop = False
      txtModel_Name.TabStop = False
      txtRemark.TabStop = False

      Call RecentUse(3)
      Call mCGridEx1.Prompt_Clear
      Call mCGridEx1.Rebind
      grdData1.ColumnAutoResize = True
      
      If mCArray2.ItemCount > 0 Then
         cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
         cmdMTDel.enabled = cBoolTag(cmdMTDel.tag)
      Else
         cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
         cmdMTDel.enabled = False
      End If

   End If

   If cmdCancel.Visible Then
      cmdExit.Visible = False
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrd()
On Error GoTo ErrHandle

   Call grdData1.Rebind(0)
   grdData1.ColumnAutoResize = True
   Call grdData2.Rebind(0)
   grdData2.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrd")
   err.Raise gErrhandler.LastErrNo, "ClearGrd", gErrhandler.LastErrMsg
End Sub

Private Sub SetMode2()
On Error GoTo ErrHandle

   Select Case mMode2
      Case Initial
         grdData2.enabled = True

      Case Ready
         grdData2.enabled = True

      Case Add
         grdData2.enabled = False

      Case Edit
         grdData2.enabled = False

   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode2")
   err.Raise gErrhandler.LastErrNo, "SetMode2", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS414 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModel_Code_Change()
On Error GoTo ErrHandle
   
   If mMode <> Add Then
      Call ClearSubData

      mMode = Initial
      Call SetMode(Me, mMode)
      Call RecentUse(0)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModel_Code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim MODEL_CODE As String
   Dim Errcode As Long
      
   If mMode <> Add Then
      If KeyCode = 13 Then
      
         If Not CheckKeyPress_Permission(cmdModelID.tag, KeyCode) Then
            GoTo BEFORE_EXIT
         End If
      
         If Trim$(txtModel_Code.Text) = "" Then
            mMode = Initial
            Call SetMode(Me, mMode)
            Call SetLocalMode
            mLock.UnlockUI
            txtModel_Code.SetFocus
            GoTo BEFORE_EXIT
         Else
            MODEL_CODE = Trim$(txtModel_Code.Text)
            Call LoadMasterSystem
            grdData1.Rebind (0)
            If Not LoadData(MODEL_CODE) Then
               Call ClearAllData
               mMode = Initial
               Call SetMode(Me, mMode)
               Call RecentUse(0)
               Me.enabled = True
               GoTo BEFORE_EXIT:
            End If
            mMode = Ready
            Call SetMode(Me, mMode)
            Call SetLocalMode
            If mCArray2.ItemCount > 0 Then
               cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
               cmdMTDel.enabled = cBoolTag(cmdMTDel.tag)
            Else
               cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
               cmdMTDel.enabled = False
            End If
         End If
         
         Me.enabled = True
         If txtModel_Code.enabled Then
            Call SetHighLightTextBox(txtModel_Code)
         End If
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtModel_Code.enabled Then
      txtModel_Code.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function LoadData(pModel_code As String) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim strServiceName As String
Dim rcode As Long
Dim Rowcountn As Long
Dim Rowcountm As Long
Dim sData As String
Dim sChek As String
Dim i As Long
Dim j As Long
Dim sEq_system_id As String
Dim sMainEq As String
Dim sWeight As String

   LoadData = False
   
   '******** Clear Grddata1 ******
'   mCArray1.Clear
'   mCGridEx1.DataClear
   
   '******** Clear Grddata2 ******
   mCArray2.Clear
   mCGridEx2.DataClear
   
   lngSin = gSASc.SASDAlloc
   
   strServiceName = "E4_GetModelWeight"

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MODEL_CODE", pModel_code) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   MODEL_WEIGHT_ID = gSASc.SASDGetValue(lngSout, "MODEL_WEIGHT_ID")
   SP_ID = gSASc.SASDGetValue(lngSout, "SP_ID")
   cboModelType.listindex = val(SP_ID) - 1
   txtModel_Name.Text = gSASc.SASDGetValue(lngSout, "MODEL_NAME")
   txtRemark.Text = gSASc.SASDGetValue(lngSout, "REMARK")
   txtCreater.Text = gSASc.SASDGetValue(lngSout, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSASc.SASDGetValue(lngSout, "CREATE_DATETIME"))
   txtUpdater.Text = gSASc.SASDGetValue(lngSout, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME"))
   
   '**************GRDDATA 1*************
   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNTn")
   Rowcountn = val(sData)

   ReDim pData(CONST_COL_GRDDATA1_COUNT - 1) As String

   For i = 0 To Rowcountn - 1
      sEq_system_id = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_ID" & "[" & i & "]")
      For j = 1 To mCArray1.ItemCount
         sMainEq = mCArray1.Data(j, CONST_EQ_GRDDATA1_SYSTEM_ID)
         If sMainEq = sEq_system_id Then
            sWeight = gSASc.SASDGetValue(lngSout, "WEIGHT" & "[" & i & "]")
            mCArray1.Data(j, CONST_GRDDATA1_WEIGHT) = sWeight
         End If
      Next j
   Next i
   
   mCGridEx1.Rebind
   grdData1.ColumnAutoResize = True
   
   '***************GRDDATA 2*************
   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNTm")
   Rowcountm = val(sData)

   ReDim pData(CONST_COL_GRDDATA2_COUNT - 1) As String

   For i = 0 To Rowcountm - 1
      pData(CONST_EQ_GRDDATA2_NO) = i + 1
      pData(CONST_EQ_GRDDATA2_EQ_TYPE_CODE) = gSASc.SASDGetValue(lngSout, "EQ_TYPE_CODE" & "[" & i & "]")
      pData(CONST_EQ_GRDDATA2_EQ_TYPE_NAME) = gSASc.SASDGetValue(lngSout, "EQ_TYPE_NAME" & "[" & i & "]")
      mCArray2.Add pData
   Next i

   mCGridEx2.Rebind

   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub LoadMasterSystem()
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim mRecordCount As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim strOrderBy As String
   
   strServiceName = "E4_LstEquipSystem"
   strOrderBy = "1"
   
   mCArray1.Clear
   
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
   ReDim pData(CONST_COL_GRDDATA1_COUNT - 1) As String
   
   For i = 0 To mRecordCount - 1
      pData(CONST_EQ_GRDDATA1_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID", i)
      pData(CONST_EQ_GRDDATA1_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE", i)
      pData(CONST_EQ_GRDDATA1_SYSTEM_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_NAME", i)
      pData(CONST_GRDDATA1_WEIGHT) = 0
      
      If Not mCArray1.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
'   mCGridEx1.Rebind
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadMasterSystem")
   err.Raise gErrhandler.LastErrNo, "LoadMasterSystem", gErrhandler.LastErrMsg
End Sub

Private Sub RefreshGridNo2()
On Error GoTo ErrHandle

   Dim i As Long
   For i = 1 To mCArray2.ItemCount
      mCArray2.Data(i, CONST_EQ_GRDDATA2_NO) = CStr(i)
   Next i

   mCGridEx2.Rebind
   grdData2.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshGridNo3")
   err.Raise gErrhandler.LastErrNo, "RefreshGridNo3", gErrhandler.LastErrMsg
End Sub

Private Sub RecentUse(plong As Long)
On Error GoTo ErrHandle
   
   If plong = 0 Then 'Normal
      grdData1.enabled = False
      grdData1.AllowEdit = False
      fraGrdData.enabled = False
      fraEvent.enabled = True
      cmdMTAdd.enabled = False
      cmdMTDel.enabled = False
'      fraMachineType.Enabled = False
   ElseIf plong = 1 Then
      grdData1.enabled = True
      grdData1.AllowEdit = True
      fraGrdData.enabled = True
      fraEvent.enabled = True
'      fraMachineType.Enabled = False
      cmdMTAdd.enabled = False
      cmdMTDel.enabled = False
   ElseIf plong = 2 Then
      grdData1.enabled = False
      grdData1.AllowEdit = False
      fraGrdData.enabled = False
      fraEvent.enabled = False
   ElseIf plong = 3 Then  'Ready
      grdData1.enabled = True
      grdData1.AllowEdit = False
      fraGrdData.enabled = True
      fraEvent.enabled = True
      cmdMTAdd.enabled = cBoolTag(cmdMTAdd.tag)
      cmdMTDel.enabled = cBoolTag(cmdMTDel.tag)
'      fraMachineType.Enabled = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RecentUse")
   err.Raise gErrhandler.LastErrNo, "RecentUse", gErrhandler.LastErrMsg
End Sub

Private Sub ClearAllData()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
          obj.Text = ""
      End If
      If (TypeOf obj Is ComboBox) Then
          obj.listindex = -1
      End If
      If (TypeOf obj Is CheckBox) Then
          obj.value = False
      End If
   Next obj
   cboModelType.Text = ""
   
   mCGridEx1.DataClear
   grdData1.Rebind
   
   mCGridEx2.DataClear
   grdData2.Rebind
'   Call LoadMasterSystem
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData")
   err.Raise gErrhandler.LastErrNo, "ClearAllData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData()
On Error GoTo ErrHandle

   txtModel_Name.Text = ""
   txtRemark.Text = ""
   cboModelType.listindex = -1
   txtCreater.Text = ""
   txtCreateDate.Text = ""
   txtUpdateDate.Text = ""
   txtUpdater.Text = ""
   mCGridEx1.DataClear
   mCGridEx2.DataClear
   grdData1.Rebind
   grdData2.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle

   ValidateMainData = False
   
   If Len(Trim$(txtModel_Code.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, lblModelID.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtModel_Code.enabled Then
         txtModel_Code.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtModel_Name.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อรูปแบบค่าถ่วงน้ำหนัก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtModel_Name.enabled Then
         txtModel_Name.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboModelType.Text)) > 0 Then
      If ListIndexID(cboModelType) = -1 Then
         MsgBox GetMsg(Invalid_Data, lblTo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If cboModelType.enabled Then
            cboModelType.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
   Else
      MsgBox GetMsg(Missing_Data, lblTo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If cboModelType.enabled Then
         cboModelType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateMainData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateGridData() As Boolean
On Error GoTo ErrHandle
Dim sWeight As String
Dim i As Long

   ValidateGridData = False
   
   For i = 0 To mCArray1.ItemCount - 1
      
      sWeight = Format$(mCArray1(i + 1, CONST_GRDDATA1_WEIGHT), "0.00")
      If sWeight = "" Then
         sWeight = "0"
      End If
      
      If val(sWeight) > 999.99 Then
         MsgBox GetMsg(Invalid_Data, "ค่าถ่วงน้ำหนัก", "(ตัวเลข3หลักและทศนิยม2หลัก)"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If grdData1.enabled Then
            grdData1.row = i + 1
            grdData1.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
   Next i
   
   ValidateGridData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateGridData")
   err.Raise gErrhandler.LastErrNo, "ValidateGridData", gErrhandler.LastErrMsg
End Function

Private Function InsertModelWeight() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim sWeight As String
   Dim tmp As String
   Dim i As Long
   
   Dim lngRetCode As Long
   Dim strRetMsg As String

   InsertModelWeight = False
   
   strServiceName = "E4_InsModelWeight"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MODEL_CODE", Trim$(txtModel_Code.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SP_ID", CStr(cboModelType.listindex + 1)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MODEL_NAME", Trim$(txtModel_Name.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT
   End If
 
   For i = 0 To mCArray1.ItemCount - 1
      If Not SASDAddVar_Array(gSASc, lngSin, "EQ_SYSTEM_ID", mCArray1(i + 1, CONST_EQ_GRDDATA1_SYSTEM_ID), i) Then
         GoTo BEFORE_EXIT
      End If
      
      sWeight = Format$(mCArray1(i + 1, CONST_GRDDATA1_WEIGHT), "0.00")
      If sWeight = "" Then
         sWeight = "0"
      End If
      
      mCArray1.Data(i + 1, CONST_GRDDATA1_WEIGHT) = sWeight
      If Not SASDAddVar_Array(gSASc, lngSin, "WEIGHT", sWeight, i) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNTn", mCArray1.ItemCount) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Call SASDShow_Return_Insert(gSASc, lngSout, lngRetCode, strRetMsg)
   
   If lngRetCode = RET_DUPLICATE_DATA Then
      tmp = SASDGetValue(gSASc, lngSout, "DUP_NAME")
      If tmp = "MODEL_CODE" Then
         Me.enabled = True
         If txtModel_Code.enabled Then
            txtModel_Code.SetFocus
         End If
      ElseIf tmp = "MODEL_NAME" Then
         Me.enabled = True
         If txtModel_Name.enabled Then
            txtModel_Name.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   ElseIf lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If

   InsertModelWeight = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertModelWeight")
   err.Raise gErrhandler.LastErrNo, "InsertModelWeight", gErrhandler.LastErrMsg
End Function

Private Function UpdateModelWeight() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim sWeight As String
   Dim i As Long
   Dim tmp As String
   Dim lngRetCode As Long
   Dim strRetMsg As String

   UpdateModelWeight = False
   
   strServiceName = "E4_UpdModelWeight"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MODEL_WEIGHT_ID", MODEL_WEIGHT_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MODEL_CODE", Trim$(txtModel_Code.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MODEL_NAME", Trim$(txtModel_Name.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 0 To mCArray1.ItemCount - 1
      If Not SASDAddVar_Array(gSASc, lngSin, "EQ_SYSTEM_ID", mCArray1(i + 1, CONST_EQ_GRDDATA1_SYSTEM_ID), i) Then
         GoTo BEFORE_EXIT
      End If
      
      sWeight = Format$(mCArray1(i + 1, CONST_GRDDATA1_WEIGHT), "0.00")
      If sWeight = "" Then
         sWeight = "0"
      End If
      
      mCArray1.Data(i + 1, CONST_GRDDATA1_WEIGHT) = sWeight
      If Not SASDAddVar_Array(gSASc, lngSin, "WEIGHT", sWeight, i) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNTn", mCArray1.ItemCount) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Call SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg)
   
   If lngRetCode = RET_DUPLICATE_DATA Then
      tmp = SASDGetValue(gSASc, lngSout, "DUP_NAME")
      If tmp = "MODEL_CODE" Then
         Me.enabled = True
         If txtModel_Code.enabled Then
            txtModel_Code.SetFocus
         End If
      ElseIf tmp = "MODEL_NAME" Then
         Me.enabled = True
         If txtModel_Name.enabled Then
            txtModel_Name.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   ElseIf lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   mCGridEx1.Rebind

   UpdateModelWeight = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateModelWeight")
   err.Raise gErrhandler.LastErrNo, "UpdateModelWeight", gErrhandler.LastErrMsg
End Function

Private Function DeleteModelWeight() As Boolean
On Error GoTo ErrHandle

   Dim strServiceName As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strRetMsg As String
   
   DeleteModelWeight = False
   
   strServiceName = "E4_DelModelWeight"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MODEL_WEIGHT_ID", MODEL_WEIGHT_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteModelWeight = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteModelWeight")
   err.Raise gErrhandler.LastErrNo, "DeleteModelWeight", gErrhandler.LastErrMsg
End Function

Private Sub GetModel_Weight_id(pModel_code As String)
On Error GoTo ErrHandle
Dim service_name As String
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
   
   pSASD = gSASc.SASDAlloc
   
   service_name = "E4_GetModelWeight"

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "MODEL_CODE", pModel_code) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, service_name, pSASD, rcode, 60) Then
      GoTo BEFORE_EXIT
   End If

   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , service_name & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")

   If val(sData) <> RET_OK Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   Else
      'Output Data
      MODEL_WEIGHT_ID = gSASc.SASDGetValue(rcode, "MODEL_WEIGHT_ID")
   End If
   
BEFORE_EXIT:
   Call gSASc.SASDFree(pSASD)
   Exit Sub
ErrHandle:
   Call gSASc.SASDFree(pSASD)
   Call gErrhandler.LogError(MODULE_NAME, "GetModel_Weight_id")
   err.Raise gErrhandler.LastErrNo, "GetModel_Weight_id", gErrhandler.LastErrMsg
End Sub

Private Function ListIndexID(Combo1 As ComboBox) As Long
On Error GoTo ErrHandle
   Dim pData As Long
   
   If Combo1.listindex = -1 Then
      pData = FindStringIndex(Combo1, Combo1.Text, True)
   Else
      pData = Combo1.listindex
   End If
   ListIndexID = pData
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListIndexID")
   err.Raise gErrhandler.LastErrNo, "ListIndexID", gErrhandler.LastErrMsg
End Function

Private Sub SetTextFromIndex(cbo As ComboBox, ListIndexEx As Long)
On Error GoTo ErrHandle
Dim i As Long
   
   If ListIndexEx <> -1 Then
      If cbo.ListCount - 1 >= ListIndexEx Then
         cbo.Text = cbo.List(ListIndexEx)
      Else
         cbo.Text = ""
      End If
   Else
      cbo.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextFromIndex")
   err.Raise gErrhandler.LastErrNo, "SetTextFromIndex", gErrhandler.LastErrMsg
End Sub

Private Function SearchTextCombo(Combo1 As ComboBox, pData As Long) As String
On Error GoTo ErrHandle

   Combo1.listindex = pData
   Call SetTextFromIndex(Combo1, pData)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchTextCombo")
   err.Raise gErrhandler.LastErrNo, "SearchTextCombo", gErrhandler.LastErrMsg
End Function

