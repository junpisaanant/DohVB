VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS501_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "สำเนาอัตรากำลัง"
   ClientHeight    =   5865
   ClientLeft      =   5370
   ClientTop       =   2685
   ClientWidth     =   6075
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5865
   ScaleWidth      =   6075
   Begin VB.CheckBox ChkSelect 
      Height          =   225
      Left            =   120
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   480
      Width           =   225
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   225
      TabIndex        =   1
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   4620
      TabIndex        =   0
      Top             =   5445
      Width           =   1230
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   4635
      Left            =   120
      TabIndex        =   2
      Top             =   750
      Width           =   5805
      _ExtentX        =   10239
      _ExtentY        =   8176
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   4
      Column(1)       =   "frmEMSS501_1.frx":0000
      Column(2)       =   "frmEMSS501_1.frx":0180
      Column(3)       =   "frmEMSS501_1.frx":02C4
      Column(4)       =   "frmEMSS501_1.frx":0404
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS501_1.frx":04DC
      FormatStyle(2)  =   "frmEMSS501_1.frx":0638
      FormatStyle(3)  =   "frmEMSS501_1.frx":06E8
      FormatStyle(4)  =   "frmEMSS501_1.frx":079C
      FormatStyle(5)  =   "frmEMSS501_1.frx":0874
      FormatStyle(6)  =   "frmEMSS501_1.frx":092C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS501_1.frx":0A0C
   End
   Begin EMS.SmartTextBox txtDoh_Name 
      Height          =   315
      Left            =   3195
      TabIndex        =   3
      Top             =   90
      Width           =   2715
      _ExtentX        =   4789
      _ExtentY        =   556
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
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
   Begin EMS.SmartTextBox txtDoh_No 
      Height          =   315
      Left            =   1680
      TabIndex        =   5
      Top             =   90
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   556
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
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
   Begin VB.Label lblSelect 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกทั้งหมด "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   1
      Left            =   420
      MouseIcon       =   "frmEMSS501_1.frx":0BE4
      MousePointer    =   99  'Custom
      TabIndex        =   7
      Top             =   480
      Width           =   900
   End
   Begin VB.Label lblPersonalName 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "หมายเลขเครื่องจักรกล"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   -330
      TabIndex        =   4
      Top             =   135
      Width           =   1965
   End
End
Attribute VB_Name = "frmEMSS501_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS501_1"
Private Const SCREEN_ID = "EMSS501_1"
Private Const TITLE_NAME = "กำหนดระบบที่ซ่อม"

Dim mCArray As CgrdArray
Dim mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 6
Private Const CONST_SELECT = 0
Private Const CONST_EQ_SYSTEM_CODE = 1 '[n] รหัสระบบ
Private Const CONST_EQ_SYSTEM_NAME = 2  '[n] ชื่อระบบ
Private Const CONST_EQUIP_IND_ID = 3    '[n]   ดัชนีสภาพ
Private Const CONST_EQ_SYSTEM_ID = 4  '[n]   ID ของ SYSTEM
Private Const CONST_FLAG_REPAIR = 5    '[n] Y: REPAIRN: NO REPAIR

Private mConfirmOK As Boolean
Private mORG_ID As String
Private mBUDGET_YEAR As String
Private mDOH_ID As String
Private mDOH_NO As String
Private mDOH_NAME As String

Public Property Set gArrayAction(pData As CgrdArray)
   Set mCArray = pData
End Property

Public Property Get gConfirmOK() As Boolean
   gConfirmOK = mConfirmOK
End Property

Public Property Let gORG_ID(pData As String)
   mORG_ID = pData
End Property

Public Property Let gBUDGET_YEAR(pData As String)
   mBUDGET_YEAR = pData
End Property

Public Property Let gDOH_ID(pData As String)
   mDOH_ID = pData
End Property

Public Property Let gDOH_NO(pData As String)
   mDOH_NO = pData
End Property

Public Property Let gDOH_NAME(pData As String)
   mDOH_NAME = pData
End Property

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   mConfirmOK = False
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim blnNotFlag As Boolean

ValidateData = False

blnNotFlag = False
For i = 1 To mCArray.ItemCount
   If val(mCArray.data(i, CONST_SELECT)) <> 0 Then
      blnNotFlag = True
      Exit For
   End If
Next

If Not blnNotFlag Then
   Call GetResMsg(0, GetMsg(Require_Check_InGrid, "ระบบที่ซ่อม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If grdEX.Enabled Then grdEX.SetFocus
   GoTo BEFORE_EXIT
End If


ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   mConfirmOK = True
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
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

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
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

Call InitForm_Style(Me, True, True)
Call InitGrid
Call SETUI
Call CheckGrid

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

Private Sub SETUI()
On Error GoTo ErrHandle

Call CenterForm(Me)

txtDoh_No.Text = mDOH_NO
txtDoh_Name.Text = mDOH_NAME

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เลือก", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อระบบ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ดัชนีสภาพฯ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_SYSTEM_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_REPAIR", 0, jgexAlignLeft, , , False)
m_TotalWidth = 9
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Call mCArray.Init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)
grdEX.AllowEdit = True
Call mCGridEx.Prompt_Add(CONST_SELECT + 1)
mCGridEx.NotColumnResize = False
mCGridEx.Rebind
grdEX.ColumnAutoResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mCArray Is Nothing Then Set mCArray = Nothing
If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
If Not mLock Is Nothing Then Set mLock = Nothing
If Not frmEMSS501_1 Is Nothing Then Set frmEMSS501_1 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ChkSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If ChkSelect.Value Then
   Call ListCheckBox(-1)
Else
   Call ListCheckBox(0)
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ChkSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub ListCheckBox(ByVal mCase As Integer)
On Error GoTo ErrHandle
Dim i As Long
  For i = 1 To mCArray.ItemCount
     mCArray.data(i, 0) = mCase
  Next
  
  mCGridEx.Rebind
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListCheckBox")
   Err.Raise gErrhandler.LastErrNo, "ListCheckBox", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call CheckGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CheckGrid()
On Error GoTo ErrHandle
  Dim i As Long
   Dim lSum As Long
   
   For i = 1 To grdEX.ItemCount
     If i = grdEX.RowIndex(grdEX.Row) Then
          If val(grdEX.Value(CONST_SELECT + 1)) <> 0 Then
             lSum = lSum + 1
          End If
     Else
         If val(mCArray.data(i, CONST_SELECT)) <> 0 Then
            lSum = lSum + 1
         End If
     End If
   Next

     
   
   If lSum = grdEX.ItemCount Then
      ChkSelect.Value = 1
   Else
      ChkSelect.Value = 0
   End If
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckGrid", gErrhandler.LastErrMsg
End Sub
