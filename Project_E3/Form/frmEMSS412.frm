VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS412 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "&H00E0E0E0&"
   ClientHeight    =   7050
   ClientLeft      =   1395
   ClientTop       =   2160
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdSp1 
      Caption         =   "สำเนารูปแบบการซ่อม"
      Height          =   300
      Left            =   5760
      TabIndex        =   23
      Top             =   6600
      Width           =   1875
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame3"
      Height          =   795
      Left            =   0
      TabIndex        =   35
      Top             =   0
      Width           =   11655
      Begin VB.ComboBox cboModelType 
         Height          =   315
         ItemData        =   "frmEMSS412.frx":0000
         Left            =   8850
         List            =   "frmEMSS412.frx":0002
         TabIndex        =   3
         Top             =   60
         Width           =   2715
      End
      Begin VB.CheckBox chkStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้"
         Height          =   255
         Left            =   9960
         TabIndex        =   5
         Top             =   480
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CommandButton cmdModelID 
         Caption         =   "..."
         Height          =   300
         Left            =   2160
         TabIndex        =   1
         Top             =   60
         Width           =   300
      End
      Begin EMS.SmartTextBox txtModel_Name 
         Height          =   315
         Left            =   2820
         TabIndex        =   2
         Top             =   60
         Width           =   4215
         _ExtentX        =   7435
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
         Left            =   1500
         TabIndex        =   4
         Top             =   420
         Width           =   8235
         _ExtentX        =   14526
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
         Left            =   1500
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
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2580
         TabIndex        =   39
         Top             =   60
         Width           =   195
      End
      Begin VB.Label lblTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิดเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7470
         TabIndex        =   38
         Top             =   60
         Width           =   1245
      End
      Begin VB.Label lblModelID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสรูปแบบการซ่อม"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   75
         TabIndex        =   37
         Top             =   60
         Width           =   1380
      End
      Begin VB.Label lblMan1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   195
         Left            =   780
         TabIndex        =   36
         Top             =   420
         Width           =   675
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   5295
      Left            =   60
      TabIndex        =   27
      Top             =   840
      Width           =   11535
      Begin GridEX20.GridEX grdData 
         Height          =   3135
         Left            =   210
         TabIndex        =   6
         Top             =   240
         Width           =   11115
         _ExtentX        =   19606
         _ExtentY        =   5530
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   4
         Column(1)       =   "frmEMSS412.frx":0004
         Column(2)       =   "frmEMSS412.frx":0154
         Column(3)       =   "frmEMSS412.frx":0254
         Column(4)       =   "frmEMSS412.frx":034C
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS412.frx":0460
         FormatStyle(2)  =   "frmEMSS412.frx":0540
         FormatStyle(3)  =   "frmEMSS412.frx":069C
         FormatStyle(4)  =   "frmEMSS412.frx":074C
         FormatStyle(5)  =   "frmEMSS412.frx":0800
         FormatStyle(6)  =   "frmEMSS412.frx":08D8
         ImageCount      =   0
         PrinterProperties=   "frmEMSS412.frx":0990
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1335
         Left            =   1620
         TabIndex        =   32
         Top             =   3720
         Width           =   8055
         Begin VB.CommandButton cmdSysID 
            Caption         =   "..."
            Height          =   300
            Left            =   1440
            TabIndex        =   8
            Top             =   420
            Width           =   300
         End
         Begin VB.CommandButton cmdAdd_Detail 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   6600
            TabIndex        =   11
            Top             =   180
            Width           =   1100
         End
         Begin VB.CommandButton cmdEdit_Detail 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   6600
            TabIndex        =   12
            Top             =   540
            Width           =   1100
         End
         Begin VB.CommandButton cmdDelete_Detail 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   6600
            TabIndex        =   13
            Top             =   900
            Width           =   1100
         End
         Begin EMS.SmartTextBox txtEq_System_Name 
            Height          =   315
            Left            =   1860
            TabIndex        =   9
            Top             =   420
            Width           =   4335
            _ExtentX        =   7646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtMonitor_Cycle 
            Height          =   315
            Left            =   1020
            TabIndex        =   10
            Top             =   840
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   6
            MaxValue        =   999999999
            MaxLength       =   11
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
         Begin EMS.SmartTextBox txtEq_System_Code 
            Height          =   315
            Left            =   1020
            TabIndex        =   7
            Top             =   420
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
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ก.ม./ช.ม./วัน"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2640
            TabIndex        =   40
            Top             =   840
            Width           =   1155
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสระบบ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   60
            TabIndex        =   34
            Top             =   420
            Width           =   915
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รอบ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   600
            TabIndex        =   33
            Top             =   840
            Width           =   375
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   25
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   60
      TabIndex        =   18
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1200
      TabIndex        =   19
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2340
      TabIndex        =   20
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9300
      TabIndex        =   24
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10440
      TabIndex        =   26
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3480
      TabIndex        =   21
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4620
      TabIndex        =   22
      Top             =   6600
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   9660
      TabIndex        =   17
      Top             =   6240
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
      Left            =   6660
      TabIndex        =   16
      Top             =   6240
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
      Left            =   3660
      TabIndex        =   15
      Top             =   6240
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
      Left            =   540
      TabIndex        =   14
      Top             =   6240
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
      Left            =   0
      TabIndex        =   31
      Top             =   6240
      Width           =   495
   End
   Begin VB.Label lblCreateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   255
      Left            =   2880
      TabIndex        =   30
      Top             =   6240
      Width           =   735
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   255
      Left            =   8640
      TabIndex        =   29
      Top             =   6240
      Width           =   975
   End
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   255
      Left            =   5880
      TabIndex        =   28
      Top             =   6240
      Width           =   735
   End
End
Attribute VB_Name = "frmEMSS412"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSS412"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "กำหนดรูปแบบการซ่อมบำรุง"
Private mScreenNo As String

Private Const CONST_COL_COUNT = 5
Private Const CONST_EQ_SYSTEM_ID = 0
Private Const CONST_NUMBER = 1
Private Const CONST_EQ_SYSTEM_CODE = 2
Private Const CONST_EQ_SYSTEM_NAME = 3
Private Const CONST_MONITOR_CYCLE = 4

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private MasterMode As Enum_ScrMode
Private DetailMode As Enum_ScrMode
Private SP_ID As String
Private MODEL_ID As String
Private MODEL_CODE As String
Private EQ_SYSTEM_ID As String
Private COPY_MODEL_CODE As String

Private Sub cmdAdd_Detail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   DetailMode = Add
   cmdSysID.enabled = True
   Call ClearData_Detail
   Call Case_AddData
   grdData.enabled = False
   mLock.UnlockUI
   If txtEq_System_Code.enabled Then txtEq_System_Code.SetFocus
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รูปแบบการซ่อมบำรุง"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not Delete_ToDB Then GoTo BEFORE_EXIT
   MasterMode = Initial
   DetailMode = Initial
   Call bSetUI(MasterMode)
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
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

Private Sub cmdDelete_Detail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim iRow As Long

'************** Mode add **********
   If DetailMode = Add Then
      cmdEdit_Detail.Caption = "แก้ไขรายการ"
      cmdDelete_Detail.Caption = "ลบรายการ"
      cmdSave.enabled = True
      cmdCancel.enabled = True
      Call ClearData_Detail
      Call FillData
      If grdData.ItemCount = 0 Then
         cmdSp1.enabled = cBoolTag(cmdSp1.tag)
      Else
         cmdSp1.enabled = False
      End If
      cmdSysID.enabled = False
      DetailMode = Initial
      mLock.UnlockUI
      If txtEq_System_Code.enabled Then txtEq_System_Code.SetFocus
      GoTo BEFORE_EXIT
   End If

'************** Mode Delete **********
If grdData.row > 0 Then
   If mCArray.ItemCount > 0 Then
      iRow = grdData.row
      If MsgBox(GetMsg(Delete_Data_Confirm, "รูปแบบการซ่อม"), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         mCArray.Remove grdData.RowIndex(grdData.row)
         Call ListOrderSeq
         mCGridEx.Rebind
         If grdData.ItemCount > 0 Then
            grdData.row = iRow
            cmdSp1.enabled = False
         Else
            cmdSp1.enabled = cBoolTag(cmdSp1.tag)
         End If
         Call Chk_Enable_Cmd_Detail
         Call FillData
   End If
End If

BEFORE_EXIT:
   grdData.enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ListOrderSeq()
On Error GoTo ErrHandle
Dim i As Long

   For i = 1 To mCArray.ItemCount
      mCArray.data(i, CONST_NUMBER) = i
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeq")
   err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Detail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   '************** Mode add **********
   If DetailMode = Add Then
      If Not Validate_Detail(True) Then GoTo BEFORE_EXIT
      Call Add_Data_To_Grid(True)
      cmdSp1.enabled = False
      Call ClearData_Detail
      mLock.UnlockUI
      If txtEq_System_Code.enabled Then txtEq_System_Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '************** Mode Edit **********
   If Not Validate_Detail(False) Then GoTo BEFORE_EXIT
   Call Add_Data_To_Grid(False)
   cmdSp1.enabled = False
   grdData.enabled = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Detail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Add_Data_To_Grid(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
Dim iRow As Long
Dim pData(CONST_COL_COUNT) As String

   pData(CONST_EQ_SYSTEM_ID) = EQ_SYSTEM_ID
   pData(CONST_EQ_SYSTEM_CODE) = Trim$(txtEq_System_Code.Text)
   pData(CONST_EQ_SYSTEM_NAME) = Trim(txtEq_System_Name.Text)
   pData(CONST_MONITOR_CYCLE) = Trim(txtMonitor_Cycle.Text)
   
   If blnAdd Then
      pData(CONST_NUMBER) = grdData.ItemCount + 1
      mCArray.Add pData
      mCGridEx.Rebind
      grdData.row = grdData.ItemCount
   Else
      iRow = grdData.row
      mCArray.data(grdData.RowIndex(grdData.row), CONST_EQ_SYSTEM_ID) = pData(CONST_EQ_SYSTEM_ID)
      mCArray.data(grdData.RowIndex(grdData.row), CONST_EQ_SYSTEM_CODE) = pData(CONST_EQ_SYSTEM_CODE)
      mCArray.data(grdData.RowIndex(grdData.row), CONST_EQ_SYSTEM_NAME) = pData(CONST_EQ_SYSTEM_NAME)
      mCArray.data(grdData.RowIndex(grdData.row), CONST_MONITOR_CYCLE) = pData(CONST_MONITOR_CYCLE)
      mCGridEx.Rebind
      grdData.row = iRow
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_Grid")
   err.Raise gErrhandler.LastErrNo, "Add_Data_To_Grid", gErrhandler.LastErrMsg
End Sub


Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim intLenght As Integer
Dim i As Long
Dim target As Long

   Validate_Detail = False
   target = grdData.row
   
   If Not Validate_Eq Then
      mLock.UnlockUI
      If txtEq_System_Code.enabled Then txtEq_System_Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If blncmdAdd Then
      For i = 0 To mCArray.ItemCount
         If mCArray.data(i, CONST_EQ_SYSTEM_CODE) = Trim$(txtEq_System_Code.Text) Then
            MsgBox GetMsg(Duplicate_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.enabled = True
            If txtEq_System_Code.enabled Then
               txtEq_System_Code.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next i
   Else
      For i = 0 To mCArray.ItemCount
         If i <> target Then
            If mCArray.data(i, CONST_EQ_SYSTEM_CODE) = Trim$(txtEq_System_Code.Text) Then
               MsgBox GetMsg(Duplicate_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.enabled = True
               If txtEq_System_Code.enabled Then
                  txtEq_System_Code.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Next i
      If Trim$(mCArray.data(grdData.RowIndex(grdData.row), CONST_EQ_SYSTEM_CODE)) <> Trim$(txtEq_System_Code.Text) Then
         Call GetResMsg(0, GetMsg(edit_Data_Fail, "รหัสระบบเปลี่ยน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   Validate_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function

Private Sub cmdModelID_Click()
On Error GoTo ErrHandle
Dim Frm As frmEMSS412s
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set Frm = New frmEMSS412s
   Load Frm
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      MODEL_CODE = Frm.MODEL_CODE
      Call bSetUI(MasterMode)
      txtModel_Code.Text = MODEL_CODE
      If LoadData(errcode, MODEL_CODE) Then
         Call Chk_Enable_Master(errcode)
         Call FillData
         cmdSp1.enabled = False
      End If
   End If
   Unload Frm
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdModelID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim mClsReport As clsReport
Dim errcode As Long
Dim sSPID As String

   Set mClsReport = New clsRptEMSF412
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP

   '===== Service Parameter ==========
   Call mClsReport.AddParam(Trim$(txtModel_Code.Text), "MODEL_CODE")
      
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim Frm As frmEMSS412s
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set Frm = New frmEMSS412s
   Load Frm
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      MODEL_CODE = Frm.MODEL_CODE
      Call bSetUI(MasterMode)
      txtModel_Code.Text = MODEL_CODE
      If LoadData(errcode, MODEL_CODE) Then
         Call Chk_Enable_Master(errcode)
         Call FillData
      End If
   End If
   Unload Frm
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSp1_Click()
On Error GoTo ErrHandle
Dim Frm As frmEMSS412a
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
   Set Frm = New frmEMSS412a
   Load Frm
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      COPY_MODEL_CODE = Frm.MODEL_CODE
      If LoadData(errcode, COPY_MODEL_CODE, True) Then
         Call FillData
      End If
   End If
   Unload Frm
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSp1_Click")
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
   
   frmEMSS411s.EQ_SYSTEM_LEVEL = "2"
   frmEMSS411s.show vbModal
   strID = frmEMSS411s.EQ_ID
   strCode = frmEMSS411s.EQ_Code
   strName = frmEMSS411s.EQ_Name
   Unload frmEMSS411s
   If Len(strID) = 0 Or Len(strCode) = 0 Or Len(strName) = 0 Then
      GoTo BEFORE_EXIT
   End If
   EQ_SYSTEM_ID = strID
   txtEq_System_Code.Text = strCode
   txtEq_System_Name.Text = strName

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectID")
   err.Raise gErrhandler.LastErrNo, "SelectID", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MasterMode = Add
   DetailMode = Initial
   Call bSetUI(MasterMode)
   cmdSp1.enabled = cBoolTag(cmdSp1.tag)
   chkStatus.value = 1
   cboModelType.listindex = -1
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
   mLock.UnlockUI
   If txtEq_System_Code.enabled Then txtEq_System_Code.SetFocus
   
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
   
   Dim blnEdit As Boolean
   Dim errcode As Long
   If MasterMode = Edit Then
      blnEdit = True
   Else
      blnEdit = False
   End If
   MasterMode = Initial
   Call bSetUI(Initial)
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
   If blnEdit Then
      txtModel_Code.Text = MODEL_CODE
      If Not LoadData(errcode, MODEL_CODE) Then GoTo BEFORE_EXIT
      Call Chk_Enable_Master(errcode)
      If grdData.ItemCount = 0 Then
         cmdSp1.enabled = cBoolTag(cmdSp1.tag)
      Else
         cmdSp1.enabled = False
      End If
   Else
      txtModel_Code.Text = ""
   End If
   
   If DetailMode = Add Then
      cmdEdit_Detail.Caption = "แก้ไขรายการ"
      cmdDelete_Detail.Caption = "ลบรายการ"
   End If
   cmdSysID.enabled = False
   DetailMode = Initial
   
   mLock.UnlockUI
   If txtModel_Code.enabled Then txtModel_Code.SetFocus
   
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MasterMode = Edit
   DetailMode = Initial
   Call bSetUI(MasterMode)
   cmdSp1.enabled = False
   Call Chk_Enable_Cmd_Detail
   Call FillData
   MODEL_CODE = Trim$(txtModel_Code.Text)
   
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
Dim sModel As String
Dim errcode As Long

   If Not Validate_Master Then GoTo BEFORE_EXIT
   sModel = Trim$(txtModel_Code.Text)
   If MasterMode = Add Then
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   
   MasterMode = Initial
   Call bSetUI(MasterMode)
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
   MODEL_CODE = sModel
   txtModel_Code.Text = sModel
   If Not LoadData(errcode, MODEL_CODE) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(errcode)
   Call FillData
   If grdData.ItemCount = 0 Then
      cmdSp1.enabled = cBoolTag(cmdSp1.tag)
   Else
      cmdSp1.enabled = False
   End If
   
   If DetailMode = Add Then
      cmdEdit_Detail.Caption = "แก้ไขรายการ"
      cmdDelete_Detail.Caption = "ลบรายการ"
   End If
   cmdSysID.enabled = False
   DetailMode = Initial
   
   mLock.UnlockUI
   If txtModel_Code.enabled Then txtModel_Code.SetFocus
   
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
   MasterMode = Initial
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-C"
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdModelID.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdSp1.tag = "MODEL-COPY"
   
   Call InitForm_Style(Me, True, True, True)
   Call bSetUI(MasterMode)
   Call InitGrid
   cboModelType.Clear
   cboModelType.AddItem SP_DESC1
   cboModelType.AddItem SP_DESC2
   cboModelType.AddItem SP_DESC3
   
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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รอบ(กม./ช.ม./วัน)", 2, jgexAlignRight)
   m_TotalWidth = 12

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)

   Call mCArray.init(5)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
   
   mCGridEx.ColumnFormat(CONST_NUMBER + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_EQ_SYSTEM_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_EQ_SYSTEM_NAME + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_MONITOR_CYCLE + 1) = cfNone

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(ByRef errcode As Long, pModel_code As String, Optional ByVal copy As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim i As Long

   LoadData = False
   
   mCArray.Clear
   mCGridEx.DataClear
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "MODEL_CODE", pModel_code) Then GoTo BEFORE_EXIT
   

   If Not CallService(gSASc, "E4_GetModel", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, rcode, , , True, "รหัสรูปแบบการซ่อม") Then
      GoTo BEFORE_EXIT
   End If
   
   'Output Data
   If copy = False Then
      SP_ID = gSASc.SASDGetValue(rcode, "SP_ID")
      cboModelType.listindex = val(SP_ID) - 1
      MODEL_ID = gSASc.SASDGetValue(rcode, "MODEL_ID")
      txtModel_Name.Text = gSASc.SASDGetValue(rcode, "MODEL_NAME")
      txtRemark.Text = gSASc.SASDGetValue(rcode, "REMARK")
      sChek = gSASc.SASDGetValue(rcode, "STATUS")
      If sChek = gSTATUS_OK Then
         chkStatus.value = 1
      Else
         chkStatus.value = 0
      End If
      txtCreater.Text = gSASc.SASDGetValue(rcode, "CREATE_USER")
      txtCreateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))
      txtUpdater.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
      txtUpdateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   End If
   
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      pData(CONST_NUMBER) = i + 1
      pData(CONST_EQ_SYSTEM_ID) = gSASc.SASDGetValue(rcode, "EQ_SYSTEM_ID" & "[" & i & "]")
      pData(CONST_MONITOR_CYCLE) = Format_Number(gSASc.SASDGetValue(rcode, "MONITOR_CYCLE" & "[" & i & "]"), 0, True)
      pData(CONST_EQ_SYSTEM_CODE) = gSASc.SASDGetValue(rcode, "EQ_SYSTEM_CODE" & "[" & i & "]")
      pData(CONST_EQ_SYSTEM_NAME) = gSASc.SASDGetValue(rcode, "EQ_SYSTEM_NAME" & "[" & i & "]")
      mCArray.Add pData
   Next i

   mCGridEx.Rebind

   LoadData = True

   Call CallSASDFree(gSASc, pSASD, rcode)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS412 = Nothing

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

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         EQ_SYSTEM_ID = mCArray(grdData.row, 0)
         txtEq_System_Code.Text = mCArray(grdData.row, 2)
         txtEq_System_Name.Text = mCArray(grdData.row, 3)
         txtMonitor_Cycle.Text = mCArray(grdData.row, 4)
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

Private Function bSetUI(ByVal enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As control
   Select Case enScrMode
      Case Enum_ScrMode.Initial
      
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.enabled = False
         cmdDelete.enabled = False: cmdSearch.enabled = False
         cmdPrint.enabled = False
         cmdAdd.Visible = True: cmdEdit.Visible = False
         cmdDelete.Visible = False: cmdSearch.Visible = True
         cmdPrint.Visible = False: cmdSave.Visible = False
         cmdCancel.Visible = False: cmdExit.Visible = True
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtModel_Code.name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               Else
                  UI.Locked = False
                  UI.TabStop = True
               End If
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = False
               UI.TabStop = False
               UI.Text = ""
            ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = False
               UI.TabStop = False
               UI.value = 1
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdAdd.name Or _
                  UI.name = cmdSearch.name Then
                  UI.enabled = cBoolTag(UI.tag)
               ElseIf UI.name = "cmdModelID" Then
                  UI.enabled = cBoolTag(UI.tag)
               Else
                  UI.enabled = False
               End If
            End If
         Next
         cmdExit.enabled = True
         
      Case Enum_ScrMode.Add
      
         cmdAdd.enabled = False
         cmdSave.enabled = True
         cmdCancel.enabled = True
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtCreateDate.name And UI.name <> txtCreater.name And _
                  UI.name <> txtUpdateDate.name And UI.name <> txtUpdater.name Then
                     UI.Locked = False
                     UI.TabStop = True
                     UI.Text = ""
                     UI.tag = ""
               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or _
                  UI.name = cmdAdd_Detail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdModelID" Then
                  UI.enabled = False
               Else
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = True
            ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = True
            End If
         Next
         
      Case Enum_ScrMode.Edit
      
         cmdEdit.enabled = False
         cmdSave.enabled = True
         cmdCancel.enabled = True
         cmdAdd.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtCreateDate.name And UI.name <> txtCreater.name And _
                  UI.name <> txtUpdateDate.name And UI.name <> txtUpdater.name And _
                  UI.name <> txtModel_Code.name Then
                     UI.Locked = False
                     UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = cmdAdd_Detail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  UI.enabled = False
               Else
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = True
            ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = True
            End If
         Next
         
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub ClearData_Detail()
On Error GoTo ErrHandle

   txtEq_System_Code.Text = ""
   txtEq_System_Name.Text = ""
   txtMonitor_Cycle.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Case_AddData()
On Error GoTo ErrHandle

   cmdAdd_Detail.enabled = False
   cmdEdit_Detail.enabled = True
   cmdDelete_Detail.enabled = True
   cmdEdit_Detail.Caption = "ตกลง"
   cmdDelete_Detail.Caption = "ยกเลิก"
'   cmdSave.Enabled = False
'   cmdCancel.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddData")
   err.Raise gErrhandler.LastErrNo, "Case_AddData", gErrhandler.LastErrMsg
End Sub

Private Sub Chk_Enable_Cmd_Detail()
On Error GoTo ErrHandle

   cmdAdd_Detail.enabled = True
   
   If grdData.ItemCount > 0 Then
      cmdEdit_Detail.enabled = True
      cmdDelete_Detail.enabled = True
   Else
      cmdEdit_Detail.enabled = False
      cmdDelete_Detail.enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd_Detail")
   err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Chk_Enable_Master(ByVal errcode As Long)
On Error GoTo ErrHandle

If errcode = ERR_CODE_NO_DATA Then
   cmdSp1.enabled = cBoolTag(cmdSp1.tag)
   cmdAdd.enabled = cBoolTag(cmdAdd.tag)
   cmdEdit.enabled = False
   cmdDelete.enabled = False
   cmdPrint.enabled = False
   cmdSearch.enabled = cBoolTag(cmdSearch.tag)
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdPrint.Visible = False
   cmdSearch.Visible = True
   cmdAdd.Visible = True
Else
   cmdSp1.enabled = cBoolTag(cmdSp1.tag)
   cmdAdd.enabled = cBoolTag(cmdAdd.tag)
   cmdEdit.enabled = cBoolTag(cmdEdit.tag)
   cmdDelete.enabled = cBoolTag(cmdDelete.tag)
   cmdPrint.enabled = cBoolTag(cmdPrint.tag)
   cmdSearch.enabled = cBoolTag(cmdSearch.tag)
   cmdEdit.Visible = True
   cmdDelete.Visible = True
   cmdPrint.Visible = True
   cmdSearch.Visible = True
   cmdAdd.Visible = True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sModel_code As String

Dim mServiceName As String
   Delete_ToDB = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MODEL_ID", MODEL_ID) Then GoTo BEFORE_EXIT
   
   mServiceName = "E4_DelModel"

   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If rcode <= 0 Then
      Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_INVALID_PRECONDITION Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & "มีการแมปกับ ยี่ห้อรุ่น ไม่สามารถลบได้"), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_INVALID_DATABASE Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(Delete_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   Delete_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Validate_Master() As Boolean
On Error GoTo ErrHandle

   Validate_Master = False
   
   If Len(Trim$(txtModel_Code.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสรูปแบบการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtModel_Code.enabled Then
         txtModel_Code.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtModel_Name.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อรูปแบบการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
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
   
   If Not CheckDataInGrid Then GoTo BEFORE_EXIT

   Validate_Master = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function

Private Function CheckDataInGrid() As Boolean
On Error GoTo ErrHandle
Dim i As Long

CheckDataInGrid = False

   If mCArray.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รูปแบบการซ่อม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdData.enabled Then grdData.SetFocus
      GoTo BEFORE_EXIT
   End If

CheckDataInGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataInGrid")
   err.Raise gErrhandler.LastErrNo, "CheckDataInGrid", gErrhandler.LastErrMsg
End Function

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim sData As String
Dim sSp_id As String
Dim sModel_code As String
Dim sModel_name As String
Dim sREMARK As String
Dim sStatus As String
Dim i As Long
Dim RowCount As Long
Dim sEq_system_id  As String
Dim sMonitor As String

Dim lngRetCode As Long
Dim strRetMsg As String

   Insert_ToDB = False
   
   sSp_id = cboModelType.listindex + 1
   sModel_code = Trim$(txtModel_Code.Text)
   sModel_name = Trim$(txtModel_Name.Text)
   sREMARK = Trim$(txtRemark.Text)
   If chkStatus.value = 1 Then
      sStatus = "Y"
   Else
      sStatus = "N"
   End If
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SP_ID", sSp_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MODEL_CODE", sModel_code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MODEL_NAME", sModel_name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   
   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray.ItemCount
     If Len(Trim$(mCArray.data(i, CONST_NUMBER))) <> 0 Then
   
         sEq_system_id = Trim$(mCArray.data(i, CONST_EQ_SYSTEM_ID))
         sMonitor = Format_Number(Trim$(mCArray.data(i, CONST_MONITOR_CYCLE)), 0, False)
         If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", sEq_system_id, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "MONITOR_CYCLE", sMonitor, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
   
     End If
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(RowCount)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E4_InsModel", pSASD, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Call SASDShow_Return_Insert(gSASc, lngSout, lngRetCode, strRetMsg)
   
   If lngRetCode = RET_DUPLICATE_DATA Then
      sData = SASDGetValue(gSASc, lngSout, "DUP_NAME")
      If sData = "MODEL_CODE" Then
         Me.enabled = True
         If txtModel_Code.enabled Then
            txtModel_Code.SetFocus
         End If
      ElseIf sData = "MODEL_NAME" Then
         Me.enabled = True
         If txtModel_Name.enabled Then
            txtModel_Name.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   ElseIf lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim sData As String
Dim sSp_id As String
Dim sModel_code As String
Dim sModel_name As String
Dim sREMARK As String
Dim sStatus As String
Dim i As Long
Dim RowCount As Long
Dim sEq_system_id  As String
Dim sMonitor As String

Dim lngRetCode As Long
Dim strRetMsg As String

   Update_ToDB = False
   
   sSp_id = cboModelType.listindex + 1
   sModel_code = Trim$(txtModel_Code.Text)
   sModel_name = Trim$(txtModel_Name.Text)
   sREMARK = Trim$(txtRemark.Text)
   If chkStatus.value = 1 Then
      sStatus = gSTATUS_OK
   Else
      sStatus = gSTATUS_CANCEL
   End If
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MODEL_ID", MODEL_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SP_ID", sSp_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MODEL_CODE", sModel_code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MODEL_NAME", sModel_name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   
   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray.ItemCount
     If Len(Trim$(mCArray.data(i, CONST_NUMBER))) <> 0 Then
   
         sEq_system_id = Trim$(mCArray.data(i, CONST_EQ_SYSTEM_ID))
         sMonitor = Format_Number(Trim$(mCArray.data(i, CONST_MONITOR_CYCLE)), 0, False)
         If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", sEq_system_id, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "MONITOR_CYCLE", sMonitor, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
   
     End If
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(RowCount)) Then GoTo BEFORE_EXIT
      
   If Not CallService(gSASc, "E4_UpdModel", pSASD, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   Call SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg)
   
   If lngRetCode = RET_DUPLICATE_DATA Then
      sData = SASDGetValue(gSASc, lngSout, "DUP_NAME")
      If sData = "MODEL_CODE" Then
         Me.enabled = True
         If txtModel_Code.enabled Then
            txtModel_Code.SetFocus
         End If
      ElseIf sData = "MODEL_NAME" Then
         Me.enabled = True
         If txtModel_Name.enabled Then
            txtModel_Name.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   ElseIf lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub txtModel_Code_Change()
On Error GoTo ErrHandle

   If MasterMode = Initial Then
      MasterMode = Initial
      Call bSetUI(Initial)
      Call mCArray.Clear
      Call mCGridEx.DataClear
      Call mCGridEx.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Code_Change")
   err.Raise gErrhandler.LastErrNo, "txtModel_Code_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtModel_Code_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtModel_Code)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Code_GotFocus")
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

Dim errcode As Long

   If KeyCode <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not CheckKeyDown_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
      
   If MasterMode = Initial Then
      If Trim$(txtModel_Code.Text) = "" Then
         'SendKeys "{TAB}"
      Else
         MODEL_CODE = Trim$(txtModel_Code.Text)
         Call bSetUI(MasterMode)
         If Not LoadData(errcode, MODEL_CODE) Then GoTo BEFORE_EXIT
            Call Chk_Enable_Master(errcode)
            Call FillData
      End If
   Else
      'SendKeys "{TAB}"
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
        EQ_SYSTEM_ID = Trim$(mCArray.data(grdData.RowIndex(grdData.row), CONST_EQ_SYSTEM_ID))
        txtEq_System_Code.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQ_SYSTEM_CODE)
        txtEq_System_Name.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQ_SYSTEM_NAME)
        txtMonitor_Cycle.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_MONITOR_CYCLE)
        If MasterMode <> Initial Then
            If Len(Trim$(mCArray.data(grdData.RowIndex(grdData.row), CONST_EQ_SYSTEM_ID))) <> 0 Then
                cmdAdd_Detail.enabled = True
                cmdDelete_Detail.enabled = True
                cmdEdit_Detail.enabled = True
            End If
        End If
   Else
        Call ClearData_Detail
        If MasterMode <> Initial Then
            cmdAdd_Detail.enabled = True
            cmdDelete_Detail.enabled = False
            cmdEdit_Detail.enabled = False
        End If
          
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Eq() As Boolean
On Error GoTo ErrHandle

   Validate_Eq = False

   If Len(Trim$(txtEq_System_Code.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtEq_System_Code.enabled Then
         txtEq_System_Code.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtEq_System_Name.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtEq_System_Name.enabled Then
         txtEq_System_Name.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMonitor_Cycle.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รอบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtMonitor_Cycle.enabled Then
         txtMonitor_Cycle.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(txtMonitor_Cycle.Text) Then
         MsgBox GetMsg(Invalid_Data, "รอบ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If txtMonitor_Cycle.enabled Then
            txtMonitor_Cycle.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   Validate_Eq = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Eq")
   err.Raise gErrhandler.LastErrNo, "Validate_Eq", gErrhandler.LastErrMsg
End Function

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

Private Sub txtModel_Name_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtModel_Name)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Name_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMonitor_Cycle_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMonitor_Cycle)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMonitor_Cycle_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
