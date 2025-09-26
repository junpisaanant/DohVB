VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB15 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลบัญชีเปรียบเทียบราคา พ.1-22 [frmEMSSB15]"
   ClientHeight    =   5745
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8235
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5745
   ScaleWidth      =   8235
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1455
      Left            =   30
      TabIndex        =   2
      Top             =   30
      Width           =   8145
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   2160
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
         Top             =   660
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6810
         TabIndex        =   11
         Top             =   270
         Width           =   1215
      End
      Begin VB.CommandButton cmdDateFr 
         Height          =   300
         Left            =   3270
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton cmdDateTo 
         Height          =   300
         Left            =   6120
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF1281 
         Height          =   315
         Left            =   2160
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
         Left            =   2160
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
         Left            =   5010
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
      Begin EMS.SmartTextBox txtPeriod 
         Height          =   315
         Left            =   5880
         TabIndex        =   17
         Top             =   1035
         Width           =   585
         _ExtentX        =   1032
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
      Begin VB.Label lblPeriod 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "งวดที่ตรวจรับ"
         Height          =   195
         Left            =   4875
         TabIndex        =   16
         Top             =   1035
         Width           =   945
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิงสัญญา / พ.1-28 เลขที่"
         Height          =   195
         Left            =   -420
         TabIndex        =   14
         Top             =   1035
         Width           =   2505
      End
      Begin VB.Label lblDateFr 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         Height          =   195
         Left            =   1050
         TabIndex        =   10
         Top             =   660
         Width           =   1035
      End
      Begin VB.Label lblDateTo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   4500
         TabIndex        =   9
         Top             =   660
         Width           =   435
      End
      Begin VB.Label lblF1281 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ใบตรวจรับเลขที่"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   270
         Width           =   1845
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
      FormatStyle(1)  =   "frmEMSSB15.frx":0000
      FormatStyle(2)  =   "frmEMSSB15.frx":015C
      FormatStyle(3)  =   "frmEMSSB15.frx":020C
      FormatStyle(4)  =   "frmEMSSB15.frx":02C0
      FormatStyle(5)  =   "frmEMSSB15.frx":0398
      FormatStyle(6)  =   "frmEMSSB15.frx":0450
      FormatStyle(7)  =   "frmEMSSB15.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSB15.frx":0550
   End
End
Attribute VB_Name = "frmEMSSB15"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSSB15"
Private Const FORM_TITLE = "ข้อมูลตรวจรับ(พ.1-28/1)"
Private Const SCREEN_ID = "EMSSB15"

Private f1281_service As clsF1281_DAO
Private f1281_data As clsF1281_DTO

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mLock As clsLockUI

Private blnConfirm As Boolean
Private mF1281No As String

Private Enum GRID_DATA
   COL_F128_1_ID = 0
   COL_F1281_NO
   COL_F1281_DATE
   COL_F109_NO
   COL_F128_NO
   COL_REC_SEQ_NO
   COL_SUPPLIER_NAME
   COL_TOTAL_PAY_AMT
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   Grid
End Enum

Public Property Get GET_F1281_NO() As String
   GET_F1281_NO = mF1281No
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
   
   Set f1281_service = New clsF1281_DAO
   Set f1281_data = New clsF1281_DTO
   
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
   
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบตรวจรับเลขที่", 17, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงสัญญาเลขที่", 17, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิง พ.1-28 เลขที่", 17, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่ตรวจรับ", 14, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ขาย", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 15, jgexAlignRight)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 310)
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

   Dim tabIndex As Integer

   Call SetTabIndex(txtF1281, tabIndex)

   Call SetTabIndex(mskDateFr, tabIndex)
   Call SetTabIndex(cmdDateFr, tabIndex)
   Call SetTabIndex(mskDateTo, tabIndex)
   Call SetTabIndex(cmdDateTo, tabIndex)

   Call SetTabIndex(txtDocNo, tabIndex)
   Call SetTabIndex(txtPeriod, tabIndex)

   Call SetTabIndex(cmdSearch, tabIndex)
   Call SetTabIndex(cmdClear, tabIndex)

   Call SetTabIndex(grdData, tabIndex)

   Call SetTabIndex(cmdSelect, tabIndex)
   Call SetTabIndex(cmdExit, tabIndex)

   Call SetTextBoxProperty(txtF1281, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtDocNo, 40, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtPeriod, 3, eNormal, vbCenter)

   cmdDateFr.Picture = LoadResPicture("CALENDAR", 0)
   cmdDateTo.Picture = LoadResPicture("CALENDAR", 0)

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

Private Sub SetTabIndex(frmUI As control, ByRef Index As Integer, Optional ByVal TabStop As Boolean = True)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is Frame And _
      Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton Then GoTo BEFORE_EXIT

   If Index < 0 Then GoTo BEFORE_EXIT

   frmUI.tabIndex = Index
   frmUI.TabStop = TabStop

   Index = Index + 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetTextBoxProperty(txtUI As SmartTextBox, _
                               ByVal maxLength As Integer, _
                               ByVal inputStyle As eInputStyle, _
                               ByVal alignMent As AlignmentConstants, _
                               Optional ByVal maxVal As String = gConstFormat_16Digit)
On Error GoTo ErrHandle

   txtUI.maxLength = maxLength
   txtUI.inputStyle = inputStyle
   txtUI.alignMent = alignMent

   If inputStyle = eNumberOnly Or inputStyle = eNumberHasComma Then
      If maxVal = gConstFormat_16Digit Then maxVal = gConstFormat_14
      txtUI.MaxValue = CLng(maxVal)
   ElseIf inputStyle = eCurrency Or inputStyle = eFloating Then
      txtUI.MaxValue = CDbl(maxVal)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextBoxProperty")
   Err.Raise gErrhandler.LastErrNo, "SetTextBoxProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusControl(frmUI As control)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton Then GoTo BEFORE_EXIT
      
   If Not mLock Is Nothing Then mLock.UnlockUI
   If frmUI.Visible And frmUI.Enabled Then
      frmUI.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusControl")
   Err.Raise gErrhandler.LastErrNo, "SetFocusControl", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle

   If f1281_data Is Nothing Then GoTo BEFORE_EXIT

   f1281_data.SET_F1281_NO = txtF1281.Text
   f1281_data.SET_F1281_DATE_FR = DateDMY2YMD(mskDateFr.Text)
   f1281_data.SET_F1281_DATE_TO = DateDMY2YMD(mskDateTo.Text)
   f1281_data.SET_DOC_NO = txtDocNo.Text
   f1281_data.SET_REC_SEQ_NO = txtPeriod.Text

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
   
   For i = 1 To f1281_data.GET_F1281_ARRAY_D.ItemCount
      If Not f1281_data.GetRowDataDetail(pdata, i) Then Exit For
      pdata(GRID_DATA.COL_F1281_DATE) = ThaiDate(pdata(GRID_DATA.COL_F1281_DATE))
      pdata(GRID_DATA.COL_TOTAL_PAY_AMT) = Format_Number(pdata(GRID_DATA.COL_TOTAL_PAY_AMT), , , True)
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

Private Sub ClearUI(Optional ByVal typeUI As TYPE_UI = ALL)
On Error GoTo ErrHandle

   Select Case typeUI
      Case TYPE_UI.ALL
         txtF1281.Text = ""
         mskDateFr = gConstMskDate
         mskDateTo = gConstMskDate
         txtDocNo.Text = ""
         txtPeriod.Text = ""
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
   Call SetHighLightMaskEdBox(mskDateFr)
   Call SetFocusControl(mskDateFr)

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
   Call SetHighLightMaskEdBox(mskDateTo)
   Call SetFocusControl(mskDateTo)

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

Private Function ValidateForm() As Boolean
On Error GoTo ErrHandle

   ValidateForm = False

   If mskDateFr <> gConstMskDate Then
      If mskDateTo = gConstMskDate Then mskDateTo = mskDateFr
   End If

   If Not AccValidate_Date(mskDateFr.Text, lblDateFr.Caption, False, False) Then
      Call SetFocusControl(mskDateFr)
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskDateTo.Text, lblDateFr.Caption, False, False) Then
      Call SetFocusControl(mskDateTo)
      GoTo BEFORE_EXIT
   End If
   
   If mskDateFr <> gConstMskDate And mskDateTo <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDateTo.Text, mskDateFr.Text, "วันที่ถึง", lblDateFr.Caption, DATECMP_LESSER) Then
         Call SetFocusControl(mskDateTo)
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
   mF1281No = mCArray.data(grdData.row, GRID_DATA.COL_F1281_NO)
   Call Unload(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub txtF1281_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtF1281_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPeriod_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtPeriod_Change")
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

Private Sub cmdSearch_Click()
 On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateForm Then GoTo BEFORE_EXIT

   Call GetUI

   If Not f1281_service.LstF1281(f1281_data) Then GoTo BEFORE_EXIT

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
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set f1281_service = Nothing
   Set f1281_data = Nothing
End Sub
