VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB04 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.1-01"
   ClientHeight    =   5790
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8385
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5790
   ScaleMode       =   0  'User
   ScaleWidth      =   8500
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraInput 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   30
      TabIndex        =   11
      Top             =   60
      Width           =   8295
      Begin VB.CommandButton btnClear 
         Caption         =   "ล้างเงิ่อนไข"
         Height          =   315
         Left            =   6800
         TabIndex        =   7
         Top             =   700
         Width           =   1350
      End
      Begin VB.CommandButton btnSearh 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   6795
         TabIndex        =   6
         Top             =   300
         Width           =   1350
      End
      Begin VB.CommandButton btnDateTo 
         Height          =   300
         Left            =   5820
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   700
         Width           =   375
      End
      Begin VB.CommandButton btnDateFr 
         Height          =   315
         Left            =   5805
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   300
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF101_No 
         Height          =   315
         Left            =   1965
         TabIndex        =   0
         Top             =   300
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
         Height          =   315
         Left            =   4695
         TabIndex        =   1
         Top             =   300
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDateTo 
         Height          =   315
         Left            =   4695
         TabIndex        =   4
         Top             =   705
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtSubject 
         Height          =   315
         Left            =   1965
         TabIndex        =   3
         Top             =   705
         Width           =   1500
         _ExtentX        =   2646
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
      Begin VB.Label lblF101_No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ใบขอซื้อ (พ.1-01) เลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   330
         TabIndex        =   15
         Top             =   300
         Width           =   1560
      End
      Begin VB.Label lblDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4410
         TabIndex        =   14
         Top             =   705
         Width           =   180
      End
      Begin VB.Label lblDateFr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3915
         TabIndex        =   13
         Top             =   300
         Width           =   690
      End
      Begin VB.Label lblSubject 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เรื่อง ขออนุมัติซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   690
         TabIndex        =   12
         Top             =   705
         Width           =   1170
      End
   End
   Begin VB.CommandButton btnExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7020
      TabIndex        =   10
      Top             =   5350
      Width           =   1332
   End
   Begin VB.CommandButton btnSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   9
      Top             =   5350
      Width           =   1332
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4020
      Left            =   0
      TabIndex        =   8
      Top             =   1260
      Width           =   8340
      _ExtentX        =   14711
      _ExtentY        =   7091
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSSB04.frx":0000
      FormatStyle(2)  =   "frmEMSSB04.frx":015C
      FormatStyle(3)  =   "frmEMSSB04.frx":020C
      FormatStyle(4)  =   "frmEMSSB04.frx":02C0
      FormatStyle(5)  =   "frmEMSSB04.frx":0398
      FormatStyle(6)  =   "frmEMSSB04.frx":0450
      FormatStyle(7)  =   "frmEMSSB04.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSB04.frx":0550
   End
End
Attribute VB_Name = "frmEMSSB04"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSSB04"
Private Const FORM_TITLE = "ค้นหาเอกสาร พ. 1-01"
Private Const SCREEN_ID = "EMSSB04"

Private Const F122_FLAG As String = "F"
Private Const TENDER_FLAG As String = "T"

Private f101_service As clsF101_DAO
Private f101_data As clsF101_DTO

Private mF101_ID As String
Private mF101_NO As String
Private mF101_Date As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mLock As clsLockUI

Private blnConfirm As Boolean
Private blnF101 As Boolean
Private blnF122 As Boolean
Private blnF128 As Boolean
Private blnTender As Boolean

Private Enum FORM_F101
   COL_F101_ID = 0
   COL_F101_NO
   COL_SUBECT
   COL_F101_DATE
   COL_EXPECT_PRICE
   COL_VAT_TYPE
   COL_COUNT
End Enum

Private Enum SERVICE_OPTION
   F101 = 1
   F122_TENDER
   F128
End Enum

Public Property Let SET_BLN_F101(ByVal val As Boolean)
   blnF101 = val
End Property

Public Property Let SET_BLN_F122(ByVal val As Boolean)
   blnF122 = val
End Property

Public Property Let SET_BLN_F128(ByVal val As Boolean)
   blnF128 = val
End Property

Public Property Let SET_BLN_TENDER(ByVal val As Boolean)
   blnTender = val
End Property

Public Property Get GET_F101_ID() As String
   GET_F101_ID = mF101_ID
End Property

Public Property Get GET_F101_NO() As String
   GET_F101_NO = mF101_NO
End Property

Public Property Get GET_F101_DATE() As String
   GET_F101_DATE = mF101_Date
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
   Set f101_service = New clsF101_DAO
   Set f101_data = New clsF101_DTO
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call CenterForm(Me)
   Call LoadControl
   Call HaveData
   
   mCArray.Clear
   mCGridEx.Rebind
   
   blnF101 = False
   blnF122 = False
   blnF128 = False
   blnTender = False
   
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบขอซื้อ / ขอจ้าง", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เรื่องขออนุมัติซื้อ / ขอจ้าง", 35, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงิน", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท VAT", 15, jgexAlignLeft)

   m_TotalWidth = 100
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(FORM_F101.COL_COUNT)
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

   mskDateFr = gConstMskDate
   mskDateTo = gConstMskDate
   btnDateFr.Picture = LoadResPicture("CALENDAR", 0)
   btnDateTo.Picture = LoadResPicture("CALENDAR", 0)
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      lblF101_No.Caption = "ใบขอจ้าง (พ.1-01) เลขที่"
      lblSubject.Caption = "เรื่อง ขออนุมัติจ้าง"
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub HaveData()
On Error GoTo ErrHandle

   btnSelect.Enabled = IIf(mCArray.ItemCount > 0, True, False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HaveData")
   Err.Raise gErrhandler.LastErrNo, "HaveData", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle

   If f101_data Is Nothing Then GoTo BEFORE_EXIT
   f101_data.SET_F101_NO = txtF101_No.Text
   f101_data.SET_SUBJECT = txtSubject.Text
   f101_data.SET_F101_DATE_FR = IIf(mskDateFr <> gConstMskDate, DateDMY2YMD(mskDateFr.Text), "")
   f101_data.SET_F101_DATE_TO = IIf(mskDateTo <> gConstMskDate, DateDMY2YMD(mskDateTo.Text), "")
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim pdata(FORM_F101.COL_COUNT) As String
   Dim tmpData() As String
   
   mCArray.Clear
   For i = 1 To f101_data.GET_CARRAY.ItemCount
      If Not f101_data.GetRowDataDetail(tmpData, i) Then Exit For
      pdata(FORM_F101.COL_F101_ID) = tmpData(LST_F101.COL_F101_ID)
      pdata(FORM_F101.COL_F101_NO) = tmpData(LST_F101.COL_F101_NO)
      pdata(FORM_F101.COL_SUBECT) = tmpData(LST_F101.COL_SUBECT)
      pdata(FORM_F101.COL_F101_DATE) = ThaiDate(tmpData(LST_F101.COL_F101_DATE))
      pdata(FORM_F101.COL_EXPECT_PRICE) = Format_Number(tmpData(LST_F101.COL_EXPECT_PRICE))
      pdata(FORM_F101.COL_VAT_TYPE) = tmpData(LST_F101.COL_VAT_TYPE)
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
   
   txtF101_No.Text = ""
   txtSubject.Text = ""
   mskDateFr = gConstMskDate
   mskDateTo = gConstMskDate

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

Private Sub btnDateFr_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "btnDateFr_Click")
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

Private Sub btnDateTo_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "btnDateTo_Click")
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

   If Trim$(txtF101_No.Text) <> "" Then
      If Len(txtF101_No.Text) > 20 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบเลขที่ใบขอซื้อ / ขอจ้าง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         txtF101_No.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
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
   mF101_ID = mCArray.data(grdData.row, FORM_F101.COL_F101_ID)
   mF101_NO = mCArray.data(grdData.row, FORM_F101.COL_F101_NO)
   mF101_Date = DateDMY2YMD(mCArray.data(grdData.row, FORM_F101.COL_F101_DATE))
   Call Unload(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Function LstF101() As Boolean
On Error GoTo ErrHandle
   
   LstF101 = False
   
   Dim dataFlag As String
   Dim serviceOption As Integer
   
   If blnF101 Then serviceOption = SERVICE_OPTION.F101
   If blnF128 Then serviceOption = SERVICE_OPTION.F128
   
   If blnF122 Then
      serviceOption = SERVICE_OPTION.F122_TENDER
      dataFlag = F122_FLAG
   End If
   
   If blnTender Then
      serviceOption = SERVICE_OPTION.F122_TENDER
      dataFlag = TENDER_FLAG
   End If
   
   If f101_data Is Nothing Then f101_data = New clsF101_DTO
   If Not ValidateForm Then GoTo BEFORE_EXIT
   
   If Not f101_service.LstF101(serviceOption, f101_data, dataFlag) Then GoTo BEFORE_EXIT
   
   LstF101 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF101")
   Err.Raise gErrhandler.LastErrNo, "LstF101", gErrhandler.LastErrMsg
End Function

Private Sub txtF101_No_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSubject_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtSubject_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnClear_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "btnClear_Click")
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

Private Sub btnSearh_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call GetUI
   
   If Not LstF101 Then GoTo BEFORE_EXIT
   
   Call SetUI
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnSearh_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnSelect_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "btnSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnExit_Click()
   Call Unload(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set f101_service = Nothing
   Set f101_data = Nothing
End Sub
