VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB29s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลใบเบิกซ่อมของ พ.409 [frmEMSSB29s]"
   ClientHeight    =   5745
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8235
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5745
   ScaleWidth      =   8235
   ShowInTaskbar   =   0   'False
   Begin GridEX20.GridEX grdData 
      Height          =   3735
      Left            =   30
      TabIndex        =   13
      Top             =   1500
      Width           =   8130
      _ExtentX        =   14340
      _ExtentY        =   6588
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
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSSB29s.frx":0000
      FormatStyle(2)  =   "frmEMSSB29s.frx":015C
      FormatStyle(3)  =   "frmEMSSB29s.frx":020C
      FormatStyle(4)  =   "frmEMSSB29s.frx":02C0
      FormatStyle(5)  =   "frmEMSSB29s.frx":0398
      FormatStyle(6)  =   "frmEMSSB29s.frx":0450
      FormatStyle(7)  =   "frmEMSSB29s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSB29s.frx":0550
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1455
      Left            =   30
      TabIndex        =   2
      Top             =   0
      Width           =   8145
      Begin VB.ComboBox cboDocStatus 
         Height          =   315
         Left            =   5280
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1035
         Width           =   1815
      End
      Begin EMS.SmartTextBox txtOffEqNo 
         Height          =   315
         Left            =   1680
         TabIndex        =   15
         Top             =   1035
         Width           =   2505
         _ExtentX        =   4419
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   6810
         TabIndex        =   12
         Top             =   540
         Width           =   1215
      End
      Begin VB.CommandButton cmdSerch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6810
         TabIndex        =   11
         Top             =   150
         Width           =   1215
      End
      Begin VB.CommandButton cmdDateFr 
         Height          =   300
         Left            =   2790
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton cmdDateTo 
         Height          =   300
         Left            =   5280
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF409No 
         Height          =   315
         Left            =   1680
         TabIndex        =   4
         Top             =   270
         Width           =   2505
         _ExtentX        =   4419
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin MSMask.MaskEdBox mskDateFr 
         Height          =   300
         Left            =   1680
         TabIndex        =   7
         Top             =   660
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDateTo 
         Height          =   300
         Left            =   4170
         TabIndex        =   8
         Top             =   660
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblDocStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะเอกสาร"
         Height          =   195
         Left            =   4245
         TabIndex        =   17
         Top             =   1065
         Width           =   990
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขครุภัณฑ์"
         Height          =   195
         Left            =   405
         TabIndex        =   14
         Top             =   1035
         Width           =   1200
      End
      Begin VB.Label lblDateFr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ใบเบิกซ่อมของ"
         Height          =   195
         Left            =   255
         TabIndex        =   10
         Top             =   660
         Width           =   1350
      End
      Begin VB.Label lblDateTo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   3660
         TabIndex        =   9
         Top             =   660
         Width           =   435
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบเบิกซ่อมของ"
         Height          =   195
         Left            =   210
         TabIndex        =   3
         Top             =   270
         Width           =   1395
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6960
      TabIndex        =   1
      Top             =   5310
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   0
      Top             =   5310
      Width           =   1215
   End
End
Attribute VB_Name = "frmEMSSB29s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSSB29s"
Private Const FORM_TITLE = "ข้อมูลใบเบิกซ่อมของ พ.4-09"
Private Const SCREEN_ID = "EMSSE29s"

Private f409_service As clsF409_DAO
Private f409_data As clsF409_DTO

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mLock As clsLockUI

Private blnConfirm As Boolean
Private mF409_NO As String
Private mDocStatus As String

Private Enum TYPE_UI
   ALL = 0
   Grid
End Enum

Public Property Get GET_F409_NO() As String
   GET_F409_NO = mF409_NO
End Property
Public Property Get GET_CONFIRM() As Boolean
   GET_CONFIRM = blnConfirm
End Property
Public Property Let SET_DOC_STATUS_APP(val As String)
   mDocStatus = val
End Property


Private Sub cboDocStatus_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDocStatus_Click()
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Click")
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
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   Set f409_service = New clsF409_DAO
   Set f409_data = New clsF409_DTO
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call CenterForm(Me)
   Call LoadControl
   Call HaveData
   Call LoadCboDocStatus
   
   mCArray.Clear
   mCGridEx.Rebind
   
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

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ ใบเบิกซ่อมของ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ ใบเบิกซ่อมของ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กองหรือเขตการทาง", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "แผนกหรือแขวงการทาง", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเอกสาร", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 7, jgexAlignLeft)
   
   m_TotalWidth = 20
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(GCOL_LST_F409.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub LoadControl()
On Error GoTo ErrHandle

   Dim tabIndex As Integer
   
   txtF409No.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   mskDateFr.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdDateFr.tabIndex = tabIndex: tabIndex = tabIndex + 1
   mskDateTo.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdDateTo.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   txtOffEqNo.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cboDocStatus.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdSerch.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdClear.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   grdData.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdSelect.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdExit.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   txtF409No.maxLength = 20
   txtOffEqNo.maxLength = 20
   
   cmdDateFr.Picture = LoadResPicture("CALENDAR", 0)
   cmdDateTo.Picture = LoadResPicture("CALENDAR", 0)
   
   txtF409No.TabStop = True
   txtOffEqNo.TabStop = True
   
   mskDateFr.TabStop = True
   mskDateTo.TabStop = True
   cmdDateFr.TabStop = True
   cmdDateTo.TabStop = True
   
   cmdSerch.TabStop = True
   cmdClear.TabStop = True
   
   cmdSelect.TabStop = True
   cmdExit.TabStop = True
   
   If mDocStatus <> "" Then
      lblDocStatus.Visible = False
      cboDocStatus.Visible = False
   End If
   
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub


Private Sub LoadCboDocStatus()
On Error GoTo ErrHandle
   
   cboDocStatus.AddItem "ทั้งหมด"
   cboDocStatus.AddItem "สร้างเอกสาร"
   cboDocStatus.AddItem "อนุมัติ"
   cboDocStatus.AddItem "อยู่ระหว่างการจัดจ้าง"
   cboDocStatus.AddItem "ปิดงาน"
   cboDocStatus.listindex = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboDocStatus")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub


Private Function GetDocStatus() As String
On Error GoTo ErrHandle
   Dim i As Integer
   i = cboDocStatus.listindex
   Select Case i
      Case 0
         GetDocStatus = ""
      Case 1
         GetDocStatus = "O"
      Case 2
         GetDocStatus = "A"
      Case 3
         GetDocStatus = "P"
      Case 4
         GetDocStatus = "C"
      Case Else
         GetDocStatus = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDocStatus")
   Err.Raise gErrhandler.LastErrNo, "HaveData", gErrhandler.LastErrMsg
End Function


Private Sub HaveData()
On Error GoTo ErrHandle

   cmdSelect.Enabled = IIf(mCArray.ItemCount > 0, True, False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HaveData")
   Err.Raise gErrhandler.LastErrNo, "HaveData", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle

   f409_data.SET_F409_NO = txtF409No.Text
   f409_data.SET_OFF_EQ_NO = txtOffEqNo.Text
   f409_data.SET_DATE_F409_FR = DateDMY2YMD(mskDateFr.Text)
   f409_data.SET_DATE_F409_TO = DateDMY2YMD(mskDateTo.Text)
   If mDocStatus <> "" Then
      f409_data.SET_DOC_STATUS = mDocStatus
   Else
      f409_data.SET_DOC_STATUS = GetDocStatus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle
   Dim pdata() As String
   mCArray.Clear
   
   If f409_data.GET_F409_ARRAY_LST.ItemCount < 0 Then GoTo BEFORE_EXIT
   Call CloneCGridArray(f409_data.GET_F409_ARRAY_LST, mCArray)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI(Optional ByVal typeUI As TYPE_UI = ALL)
On Error GoTo ErrHandle
   
   Select Case typeUI
      Case TYPE_UI.ALL
         txtF409No.Text = ""
         txtOffEqNo.Text = ""
         mskDateFr = gConstMskDate
         mskDateTo = gConstMskDate
         cboDocStatus.listindex = 0
         Call ClearUI(Grid)
         
      Case TYPE_UI.Grid
         mCArray.Clear
         mCGridEx.DataClear
         mCGridEx.Rebind
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub mskDateFr_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskDateTo <> gConstMskDate Then mskDateTo = gConstMskDate
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDateFr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDateFr)
   mskDateFr.SetFocus
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateFr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateTo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDateTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDateTo)
   mskDateTo.SetFocus
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateFr_GotFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetHighLightMaskEdBox(mskDateFr)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateoFr")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateTo_GotFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetHighLightMaskEdBox(mskDateTo)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
   
Private Function ValidateForm() As Boolean
On Error GoTo ErrHandle
   
   ValidateForm = False
   
   If mskDateFr <> gConstMskDate Then
      If mskDateTo = gConstMskDate Then mskDateTo = mskDateFr
   End If

   If Not Validate_Date(mskDateFr.Text, False, , lblDateFr.Caption, , False) Then
      mskDateFr.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDateTo.Text, False, , lblDateTo.Caption, , False) Then
      mskDateTo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateDateFromTo(mskDateFr.Text, mskDateTo.Text, lblDateFr.Caption, lblDateTo.Caption, False) Then
      mskDateFr.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateForm = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SelectData()
On Error GoTo ErrHandle

   blnConfirm = True
   mF409_NO = mCArray.data(grdData.row, GCOL_LST_F409.C_F409_NO)
   Call Unload(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub txtF409No_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF122No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOffEqNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearUI
   Call HaveData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSerch_Click()
 On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateForm Then GoTo BEFORE_EXIT
   
   Call GetUI
   
   If Not f409_service.LstF409(f409_data) Then GoTo BEFORE_EXIT
   
   Call SetUI
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SelectData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SelectData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   Call Unload(Me)
End Sub



Private Sub Form_Unload(Cancel As Integer)
   Set f409_service = Nothing
   Set f409_data = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mLock = Nothing
End Sub
