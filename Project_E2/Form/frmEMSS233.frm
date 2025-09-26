VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS233 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7470
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   12000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7470
   ScaleWidth      =   12000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   2100
      TabIndex        =   22
      Top             =   7080
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   9000
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   7620
      TabIndex        =   6
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   4980
      TabIndex        =   21
      Top             =   7080
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   0
      TabIndex        =   5
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   3540
      TabIndex        =   20
      Top             =   7080
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   8
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   9
      Top             =   -90
      Width           =   11715
      Begin VB.CheckBox chkActive 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้งาน"
         Height          =   285
         Left            =   2820
         TabIndex        =   4
         Top             =   5700
         Width           =   825
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   180
         TabIndex        =   10
         Top             =   6180
         Width           =   11415
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   90
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3540
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   90
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   90
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9360
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   90
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5640
            TabIndex        =   17
            Top             =   90
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8460
            TabIndex        =   16
            Top             =   90
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2880
            TabIndex        =   15
            Top             =   90
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   14
            Top             =   90
            Width           =   555
         End
      End
      Begin EMS.SmartTextBox txtRent_type_name 
         Height          =   315
         Left            =   2820
         TabIndex        =   2
         Top             =   4980
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   2820
         TabIndex        =   3
         Top             =   5340
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin GridEX20.GridEX GridEx1 
         Height          =   3735
         Left            =   1080
         TabIndex        =   0
         Top             =   720
         Width           =   9555
         _ExtentX        =   16854
         _ExtentY        =   6588
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         PreviewRowLines =   3
         HeaderStyle     =   2
         UseEvenOddColor =   -1  'True
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   5
         Column(1)       =   "frmEMSS233.frx":0000
         Column(2)       =   "frmEMSS233.frx":0140
         Column(3)       =   "frmEMSS233.frx":0288
         Column(4)       =   "frmEMSS233.frx":03A8
         Column(5)       =   "frmEMSS233.frx":04B8
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS233.frx":05F0
         FormatStyle(2)  =   "frmEMSS233.frx":06D0
         FormatStyle(3)  =   "frmEMSS233.frx":082C
         FormatStyle(4)  =   "frmEMSS233.frx":08DC
         FormatStyle(5)  =   "frmEMSS233.frx":0990
         FormatStyle(6)  =   "frmEMSS233.frx":0A68
         FormatStyle(7)  =   "frmEMSS233.frx":0B20
         ImageCount      =   0
         PrinterProperties=   "frmEMSS233.frx":0B40
      End
      Begin EMS.SmartTextBox txtRent_type_code 
         Height          =   315
         Left            =   2820
         TabIndex        =   1
         Top             =   4620
         Width           =   585
         _ExtentX        =   1032
         _ExtentY        =   556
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
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1920
         TabIndex        =   24
         Top             =   5700
         Width           =   735
      End
      Begin VB.Label Label3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อประเภทงาน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1740
         TabIndex        =   23
         Top             =   4980
         Width           =   1035
      End
      Begin VB.Label Label9 
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   2040
         TabIndex        =   19
         Top             =   5340
         Width           =   735
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสประเภทงาน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1620
         TabIndex        =   18
         Top             =   4620
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmEMSS233"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS233"
Private Const SCREEN_ID = "EMSS233"
Private Const TITLE_NAME = "ข้อมูลประเภทงาน"

Private mlRowCount As Long
Private Const mlGridCol = 5
Private msData() As String
Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode
Private CountAct As Long

Private Const CONST_COL_COUNT = 9

Private Const CONST_COUNT = 0
Private Const CONST_WORK_TYPE_CODE = 1
Private Const CONST_WORK_TYPE_NAME = 2
Private Const CONST_REMARK = 3
Private Const CONST_STATUS = 4
Private Const CONST_CREATE_USER = 5
Private Const CONST_CREATE_DATETIME = 6
Private Const CONST_UPDATE_USER = 7
Private Const CONST_UPDATE_DATETIME = 8

Private Const CONST_ORDER_BY_C = "C"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mRENT_TYPE As String
Private bFromLoad As Boolean


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Or iMode = edit Then
      Call StoreOld
   End If

   If GridEx1.ItemCount = 0 Then
      iMode = initial
   Else
      iMode = Ready
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)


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

   iModeOld = iMode
   iMode = edit
   Call SaveOld
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   cmdEdit.Enabled = False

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
   If Not MySaveClick Then GoTo BEFORE_EXIT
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
   If Not EditData Then GoTo BEFORE_EXIT
   Call StoreOld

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

   If Trim$(txtRent_type_name.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label3.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRent_type_name.SetFocus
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
   cmdSave.Left = 9000
   cmdCancel.Left = 10380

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
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   bFromLoad = True
   Call LoadData
   If Not GridEx1.ItemCount > 0 Then
      Call ClearField
      iMode = initial
   Else
      iMode = Ready
      bFromLoad = False
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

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
Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(GridEx1, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทงาน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทงาน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   m_TotalWidth = 20
   Call CrateGrid(GridEx1, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.init(9)
   Call mCGridEx.InitObject(GridEx1, mCArray, , False)

   mCGridEx.ColumnFormat(CONST_COUNT + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_WORK_TYPE_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_WORK_TYPE_NAME + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_REMARK + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_STATUS + 1) = cfNone

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim lngRowCount As Long, lngColCount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   Dim sSTATUS As String
   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORDER_BY", CONST_ORDER_BY_C) Then GoTo BEFORE_EXIT
   
   ' *** Call Service ***
   If Not CallService(gSASc, "E2_LstWorkType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, rcode, , , False) Then GoTo BEFORE_EXIT

   lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To lngRowCount - 1
      pData(CONST_COUNT) = i + 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      pData(CONST_WORK_TYPE_CODE) = pDataReturn(0)
      pData(CONST_WORK_TYPE_NAME) = pDataReturn(1)
      pData(CONST_REMARK) = pDataReturn(2)
      sSTATUS = pDataReturn(3)
      Select Case sSTATUS
         Case gSTATUS_OK
            pData(CONST_STATUS) = gOK
         Case gSTATUS_CANCEL
            pData(CONST_STATUS) = gCancel
      End Select
      pData(CONST_CREATE_USER) = pDataReturn(4)
      pData(CONST_CREATE_DATETIME) = UserDateToThai(pDataReturn(5))
      pData(CONST_UPDATE_USER) = pDataReturn(6)
      pData(CONST_UPDATE_DATETIME) = UserDateToThai(pDataReturn(7))
      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS233 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub GridEx1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         txtRent_type_code.Text = mCArray(GridEx1.RowIndex(GridEx1.row), CONST_WORK_TYPE_CODE)
         txtRent_type_name.Text = mCArray(GridEx1.RowIndex(GridEx1.row), CONST_WORK_TYPE_NAME)
         txtRemark.Text = mCArray(GridEx1.RowIndex(GridEx1.row), CONST_REMARK)
         Select Case mCArray(GridEx1.RowIndex(GridEx1.row), CONST_STATUS)
            Case gOK
               chkActive.value = 1
            Case gCancel
               chkActive.value = 0
         End Select
         txtCreateUser.Text = mCArray(GridEx1.RowIndex(GridEx1.row), CONST_CREATE_USER)
         txtCreateDate.Text = mCArray(GridEx1.RowIndex(GridEx1.row), CONST_CREATE_DATETIME)
         txtUpdateUser.Text = mCArray(GridEx1.RowIndex(GridEx1.row), CONST_UPDATE_USER)
         txtUpdateDate.Text = mCArray(GridEx1.RowIndex(GridEx1.row), CONST_UPDATE_DATETIME)
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEx1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long: Dim rcode As Long: Dim sData As String
Dim Rowcount As Long
Dim pMsgDetail  As String: Dim pMsg As String: Dim pCode As String
Dim i As Long
Dim sWORK_TYPE_CODE As String: Dim sWORK_TYPE_NAME As String
Dim sREMARK As String: Dim sSTATUS As String

   EditData = False

   If chkActive.value = 0 Then
      sSTATUS = "N"
   Else
      sSTATUS = "Y"
   End If

   sWORK_TYPE_CODE = Trim$(txtRent_type_code.Text)
   sWORK_TYPE_NAME = Trim$(txtRent_type_name.Text)
   sREMARK = Trim$(txtRemark.Text)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "WORK_TYPE_CODE", sWORK_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WORK_TYPE_NAME", sWORK_TYPE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   If Trim$(sREMARK) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   End If
   
'   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E2_UpdWorkType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_EDIT_FAIL, , "E2_UpdWorkType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_UpdWorkType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "WORK_TYPE_CODE") > 0 Then
         If txtRent_type_code.Enabled Then txtRent_type_code.SetFocus
      End If
      If InStr(pMsg, "RENT_JOB_NAME") > 0 Then
         If txtRent_type_name.Enabled Then txtRent_type_name.SetFocus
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

   EditData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function



Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = False
            End If
            If TypeOf obj Is GridEX Then
               obj.Enabled = True
            End If
         Next obj
         txtRent_type_code.Enabled = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
      Case Add
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = False
            End If
         Next obj
         If txtRent_type_code.Enabled And txtRent_type_code.Visible Then
            mLock.UnlockUI
            txtRent_type_code.SetFocus
         End If
      Case edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = True
            End If
            If TypeOf obj Is GridEX Then
               obj.Enabled = False
            End If
         Next obj
         txtRent_type_code.Enabled = False
         If txtRent_type_name.Enabled And txtRent_type_name.Visible Then
            mLock.UnlockUI
            txtRent_type_name.SetFocus
         End If

      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = False
            End If
            If TypeOf obj Is GridEX Then
               obj.Enabled = True
            End If
         Next obj
   End Select

   txtCreateUser.Locked = True
   txtCreateDate.Locked = True
   txtUpdateUser.Locked = True
   txtUpdateDate.Locked = True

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
   Next obj


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SaveOld()
On Error GoTo ErrHandle

   mRENT_TYPE = Trim$(txtRent_type_code.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   Err.Raise gErrhandler.LastErrNo, "SaveOld", gErrhandler.LastErrMsg
End Sub

Private Sub StoreOld()
On Error GoTo ErrHandle

   If GridEx1.ItemCount <> 0 Then
      Call LoadData
   Else
      Call ClearField
   End If

   If GridEx1.ItemCount > 0 Then
      iMode = Ready
   Else
      Call ClearField
      iMode = initial
   End If

   GridEx1.row = mCArray.FindPattern(0, mRENT_TYPE)

   If GridEx1.row = 1 Then
      Call GridEx1_RowColChange(1, 1)
      GridEx1.RowSelected(0) = True
   End If


   Call SetMode(Me, iMode)
   Call SetButton(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "StoreOld")
   Err.Raise gErrhandler.LastErrNo, "StoreOld", gErrhandler.LastErrMsg
End Sub

Private Sub Chk_Enable_Cmd()
On Error GoTo ErrHandle
   'GridEx1.ItemCount = 0
   If GridEx1.ItemCount > 0 Then
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)

   Else
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      cmdEdit.Visible = False
      cmdDelete.Visible = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd", gErrhandler.LastErrMsg
End Sub
Private Sub txtRent_type_code_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRent_type_code)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_type_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRent_type_name_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRent_type_name)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_type_name_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

