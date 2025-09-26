VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB26 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.1-28"
   ClientHeight    =   5790
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8385
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5790
   ScaleWidth      =   8385
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   30
      TabIndex        =   10
      Top             =   60
      Width           =   8295
      Begin EMS.SmartTextBox txtF101No 
         Height          =   315
         Left            =   1830
         TabIndex        =   15
         Top             =   660
         Width           =   1800
         _ExtentX        =   3175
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
      Begin VB.CommandButton cmdDateFr 
         Height          =   315
         Left            =   5835
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   300
         Width           =   375
      End
      Begin VB.CommandButton cmdDateTo 
         Height          =   315
         Left            =   5835
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   6800
         TabIndex        =   5
         Top             =   285
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   6800
         TabIndex        =   6
         Top             =   660
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtF128No 
         Height          =   315
         Left            =   1830
         TabIndex        =   0
         Top             =   285
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin MSMask.MaskEdBox mskDateFr 
         Height          =   300
         Left            =   4700
         TabIndex        =   1
         Top             =   300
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
         Left            =   4700
         TabIndex        =   3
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
      Begin VB.Label lblF101_No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ใบขอซื้อ (พ.1-01) เลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   180
         TabIndex        =   14
         Top             =   660
         Width           =   1560
      End
      Begin VB.Label lblDateFr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3945
         TabIndex        =   13
         Top             =   300
         Width           =   690
      End
      Begin VB.Label lblDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4455
         TabIndex        =   12
         Top             =   660
         Width           =   180
      End
      Begin VB.Label lblF128 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ใบสั่งซื้อ / สั่งจ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   255
         TabIndex        =   11
         Top             =   285
         Width           =   1485
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   8
      Top             =   5385
      Width           =   1350
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6990
      TabIndex        =   9
      Top             =   5385
      Width           =   1350
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4065
      Left            =   30
      TabIndex        =   7
      Top             =   1260
      Width           =   8310
      _ExtentX        =   14658
      _ExtentY        =   7170
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSSB26.frx":0000
      FormatStyle(2)  =   "frmEMSSB26.frx":015C
      FormatStyle(3)  =   "frmEMSSB26.frx":020C
      FormatStyle(4)  =   "frmEMSSB26.frx":02C0
      FormatStyle(5)  =   "frmEMSSB26.frx":0398
      FormatStyle(6)  =   "frmEMSSB26.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSSB26.frx":0530
   End
End
Attribute VB_Name = "frmEMSSB26"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSSB26"
Private Const FORM_TITLE = "ค้นหาเอกสาร พ. 1-28"
Private Const SCREEN_ID = "EMSSB26"

Private Const LABEL_F101_S = "ใบขอจ้าง (พ.1-01) เลขที่"

Private f128_service As clsF128_DAO
Private f128_data As clsF128_DTO

Private mF128_ID As String
Private mF128_NO As String
Private mF128_Date As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mLock As clsLockUI

Private blnConfirm As Boolean
Private blnF128 As Boolean
Private blnF1281 As Boolean

Private Enum GRID_DATA
   COL_F128_ID = 0
   COL_F128_NO
   COL_F128_DATE
   COL_SUBJECT
   COL_F101_NO
   COL_SUPPLIER_NAME
   COL_TOT_AMTOUNT
   COL_COUNT
End Enum

Private Enum SERVICE_OPTION
   F128 = 1
   F1281
End Enum

Public Property Let SET_BLN_F128(ByVal val As Boolean)
   blnF128 = val
End Property

Public Property Let SET_BLN_F1281(ByVal val As Boolean)
   blnF1281 = val
End Property

Public Property Get GET_F128_ID() As String
   GET_F128_ID = mF128_ID
End Property

Public Property Get GET_F128_NO() As String
   GET_F128_NO = mF128_NO
End Property

Public Property Get GET_F128_DATE() As String
   GET_F128_DATE = mF128_Date
End Property

Public Property Get GET_CONFIRM() As Boolean
   GET_CONFIRM = blnConfirm
End Property

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = FORM_TITLE & " [" & Format_ScreenNo(SCREEN_ID, gCurrAppPartType) & "]"
   
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   Set f128_service = New clsF128_DAO
   Set f128_data = New clsF128_DTO
   
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call CenterForm(Me)
   Call LoadControl
   Call HaveData
   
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

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบสั่งซื้อ/สั่งจ้างเลขที่", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, IIf(gCurrAppPartType = gAppType.App_Part_Type_S, "เรื่องที่ขอจ้าง", "เรื่องที่ขอซื้อ"), 55, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GRID_DATA.COL_COUNT)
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
   
   Dim Index As Integer
   
   txtF128No.tabIndex = Index: Index = Index + 1
   mskDateFr.tabIndex = Index: Index = Index + 1
   cmdDateFr.tabIndex = Index: Index = Index + 1
   txtF101No.tabIndex = Index: Index = Index + 1
   mskDateTo.tabIndex = Index: Index = Index + 1
   cmdDateTo.tabIndex = Index: Index = Index + 1
   
   cmdSearch.tabIndex = Index: Index = Index + 1
   cmdClear.tabIndex = Index: Index = Index + 1
   
   grdData.tabIndex = Index: Index = Index + 1
   
   cmdSelect.tabIndex = Index: Index = Index + 1
   cmdExit.tabIndex = Index: Index = Index + 1
   
   txtF128No.TabStop = True
   mskDateFr.TabStop = True
   cmdDateFr.TabStop = True
   txtF101No.TabStop = True
   mskDateTo.TabStop = True
   cmdDateTo.TabStop = True
   
   cmdSearch.TabStop = True
   cmdClear.TabStop = True
   
   grdData.TabStop = True
   
   cmdSelect.TabStop = True
   cmdExit.TabStop = True
   
   txtF128No.maxLength = 20
   txtF128No.inputStyle = eNormal
   
   txtF101No.maxLength = 20
   txtF101No.inputStyle = eNormal
   
   mskDateFr = gConstMskDate
   mskDateTo = gConstMskDate
   cmdDateFr.Picture = LoadResPicture("CALENDAR", 0)
   cmdDateTo.Picture = LoadResPicture("CALENDAR", 0)
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then lblF101_No.Caption = LABEL_F101_S
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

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

   If f128_data Is Nothing Then GoTo BEFORE_EXIT
   f128_data.SET_F128_NO = txtF128No.Text
   f128_data.SET_F128_DATE_FR = IIf(mskDateFr <> gConstMskDate, DateDMY2YMD(mskDateFr.Text), "")
   f128_data.SET_F128_DATE_TO = IIf(mskDateTo <> gConstMskDate, DateDMY2YMD(mskDateTo.Text), "")
   f128_data.SET_F101_NO = txtF101No.Text
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim pdata() As String
   
   mCArray.Clear
   For i = 1 To f128_data.GET_F128_ARRAY_D.ItemCount
      If Not f128_data.GetRowDataDetail(pdata, i) Then Exit For
      pdata(GRID_DATA.COL_F128_DATE) = ThaiDate(pdata(GRID_DATA.COL_F128_DATE))
      If Not mCArray.Add(pdata) Then
         GoTo BEFORE_EXIT
      End If
   Next
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub Clear()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.DataClear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear")
   Err.Raise gErrhandler.LastErrNo, "Clear", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI()
On Error GoTo ErrHandle
   
   txtF128No.Text = ""
   mskDateFr = gConstMskDate
   mskDateTo = gConstMskDate
   txtF101No.Text = ""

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
   
   'If mskDateTo <> gConstMskDate Then mskDateTo = gConstMskDate
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call Clear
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
   
   Call Clear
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
   
   Call Clear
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
   
   Call Clear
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
   Call gErrhandler.LogError(MODULE_NAME, "mskDateFr_GotFocus")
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
   
   If Not AccValidate_Lengh(txtF128No.Text, lblF128.Caption, 0, txtF128No.maxLength) Then
      txtF128No.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDateFr <> gConstMskDate Then
      If mskDateTo = gConstMskDate Then mskDateTo = mskDateFr
   End If

   If Not AccValidate_Date(mskDateFr.Text, lblDateFr.Caption) Then
      mskDateFr.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDateFr = gConstMskDate And mskDateTo <> gConstMskDate Then
      Call MsgBox(GetMsg(Missing_Data, lblDateFr.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mskDateFr.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDateTo.Text, lblDateTo.Caption) Then
      mskDateTo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDateFr <> gConstMskDate And mskDateTo <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDateFr.Text, mskDateTo.Text, lblDateFr.Caption, lblDateTo, DATECMP_GREATER) Then
         mskDateFr.SetFocus
         GoTo BEFORE_EXIT
      End If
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
   mF128_ID = mCArray.data(grdData.row, GRID_DATA.COL_F128_ID)
   mF128_NO = mCArray.data(grdData.row, GRID_DATA.COL_F128_NO)
   mF128_Date = DateDMY2YMD(mCArray.data(grdData.row, GRID_DATA.COL_F128_DATE))
   Call Unload(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub txtF101No_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call Clear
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

Private Sub txtF128No_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call Clear
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF128No_Change")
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
   
   Call Clear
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

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   If grdData.row = 0 Or grdData.row > mCArray.ItemCount Then GoTo BEFORE_EXIT
   Call SelectData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If f128_data Is Nothing Then f128_data = New clsF128_DTO
   If Not ValidateForm Then GoTo BEFORE_EXIT
   
   Dim serviceOption As Integer
   
   If blnF128 Then serviceOption = SERVICE_OPTION.F128
   If blnF1281 Then serviceOption = SERVICE_OPTION.F1281
   
   Call GetUI
   
   If Not f128_service.LstF128(serviceOption, f128_data) Then GoTo BEFORE_EXIT
   
   Call SetUI
   Call HaveData
   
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   If grdData.row = 0 Or grdData.row > mCArray.ItemCount Then GoTo BEFORE_EXIT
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

Private Sub cmdExit_Click()
   Call Unload(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set f128_service = Nothing
   Set f128_data = Nothing
End Sub

