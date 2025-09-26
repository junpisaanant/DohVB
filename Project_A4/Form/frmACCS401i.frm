VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS401i 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลการตรวจรับครุภัณฑ์สำนักงานประจำปี [frmACCS401i]"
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
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1815
      Left            =   30
      TabIndex        =   2
      Top             =   30
      Width           =   8145
      Begin VB.CommandButton cmdDocDateTo 
         Height          =   300
         Left            =   6120
         Style           =   1  'Graphical
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   1410
         Width           =   375
      End
      Begin VB.CommandButton cmdDocDateFr 
         Height          =   300
         Left            =   3270
         Style           =   1  'Graphical
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   1410
         Width           =   375
      End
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
      Begin MSMask.MaskEdBox mskDocDateFr 
         Height          =   300
         Left            =   2160
         TabIndex        =   18
         Top             =   1410
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDocDateTo 
         Height          =   300
         Left            =   5010
         TabIndex        =   19
         Top             =   1410
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblDocDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   4500
         TabIndex        =   21
         Top             =   1410
         Width           =   435
      End
      Begin VB.Label lblDocDateFr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ พ.1-28/สัญญา"
         Height          =   195
         Left            =   750
         TabIndex        =   20
         Top             =   1410
         Width           =   1335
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
         Caption         =   "วันที่ตรวจรับ"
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
      Height          =   3375
      Left            =   30
      TabIndex        =   13
      Top             =   1860
      Width           =   8130
      _ExtentX        =   14340
      _ExtentY        =   5953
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
      FormatStyle(1)  =   "frmACCS401i.frx":0000
      FormatStyle(2)  =   "frmACCS401i.frx":015C
      FormatStyle(3)  =   "frmACCS401i.frx":020C
      FormatStyle(4)  =   "frmACCS401i.frx":02C0
      FormatStyle(5)  =   "frmACCS401i.frx":0398
      FormatStyle(6)  =   "frmACCS401i.frx":0450
      FormatStyle(7)  =   "frmACCS401i.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS401i.frx":0550
   End
End
Attribute VB_Name = "frmACCS401i"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS401i"
Private Const FORM_TITLE = "ข้อมูลการตรวจรับครุภัณฑ์สำนักงานประจำปี"
Private Const SCREEN_ID = "ACCS401i"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mLock As clsLockUI

Private blnConfirm As Boolean
Private mF1281No As String
Private mF1281ID As String

Private Enum GRID_DATA
   COL_SEQ
   COL_ORG
   COL_DOC_TYPE
   COL_F128_1_NO
   COL_REC_PERIOD_NO
   COL_RECEIVE_DATE
   COL_REF_DOC_NO
   COL_REF_DOC_DATE
   COL_RECEIVE_METHOD
   COL_SELLER
   
   'hide
   
   COL_F128_1_ID
   COL_ORG_ID
   COL_F128_ID
   COL_F109_ID
   COL_ORG_CODE
   COL_SUBCODE
   COL_ORG_NAME
   COL_BUDGET_TYPE
   COL_SELLER_NAME
   COL_SELLER_ADDRESS
   COL_SELLER_TEL_NO
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   Grid
End Enum

Public Property Get GET_F1281_NO() As String
   GET_F1281_NO = mF1281No
End Property
Public Property Get GET_F1281_ID() As String
   GET_F1281_ID = mF1281ID
End Property

Public Property Get GET_CONFIRM() As Boolean
   GET_CONFIRM = blnConfirm
End Property

Private Sub cmdDocDateFr_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDocDateFr)
   Call SetHighLightMaskEdBox(mskDocDateFr)
   Call SetFocusControl(mskDocDateFr)

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT

   Call ClearUI(Grid)
   Call HaveData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocDateFr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocDateTo_Click()
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDocDateTo)
   Call SetHighLightMaskEdBox(mskDocDateTo)
   Call SetFocusControl(mskDocDateTo)

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT

   Call ClearUI(Grid)
   Call HaveData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocDateTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
     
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
   
   Call Grid_Init_Default(grdData, True, True, True)
   

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเอกสารลงทะเบียน", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบตรวจรับ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่ตรวจรับ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-28/สัญญา", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-28/สัญญา", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วิธีการ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ขาย", 5, jgexAlignLeft)

   m_TotalWidth = 23

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GRID_DATA.COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)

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
   Call SetTabIndex(mskDocDateFr, tabIndex)
   Call SetTabIndex(cmdDocDateFr, tabIndex)
   Call SetTabIndex(mskDocDateTo, tabIndex)
   Call SetTabIndex(cmdDocDateTo, tabIndex)
   
   Call SetTabIndex(cmdSearch, tabIndex)
   Call SetTabIndex(cmdClear, tabIndex)

   Call SetTabIndex(grdData, tabIndex)

   Call SetTabIndex(cmdSelect, tabIndex)
   Call SetTabIndex(cmdExit, tabIndex)

   Call SetTextBoxProperty(txtF1281, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtDocNo, 40, eNormal, vbLeftJustify)


   cmdDateFr.Picture = LoadResPicture("CALENDAR", 0)
   cmdDateTo.Picture = LoadResPicture("CALENDAR", 0)
   
   cmdDocDateFr.Picture = LoadResPicture("CALENDAR", 0)
   cmdDocDateTo.Picture = LoadResPicture("CALENDAR", 0)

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


Private Sub ClearUI(Optional ByVal typeUI As TYPE_UI = ALL)
On Error GoTo ErrHandle

   Select Case typeUI
      Case TYPE_UI.ALL
         txtF1281.Text = ""
         mskDateFr = gConstMskDate
         mskDateTo = gConstMskDate
         txtDocNo.Text = ""
         mskDocDateFr.Text = gConstMskDate
         mskDocDateTo.Text = gConstMskDate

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
   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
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
   
   Dim enErrType As Enum_ErrorType
   
   ValidateForm = False
   
   If Not AccValidate_Date_FromTo_Ex(mskDateFr, mskDateTo, "วันที่ตรวจรับ (จาก)", "วันที่ตรวจรับ (ถึง)", False, False, , enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDateFr, mskDateTo, enErrType)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDocDateFr, mskDocDateTo, "วันที่ พ.1-28/สัญญา (จาก)", "วันที่ พ.1-28/สัญญา (ถึง)", False, False, , enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDocDateFr, mskDocDateTo, enErrType)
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
   mF1281No = mCArray.data(grdData.row, GRID_DATA.COL_F128_1_NO)
   mF1281ID = mCArray.data(grdData.row, GRID_DATA.COL_F128_1_ID)
   Call Unload(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub mskDocDateFr_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If mskDocDateTo <> gConstMskDate Then mskDocDateTo = gConstMskDate

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT

   Call ClearUI(Grid)
   Call HaveData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDocDateFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocDateTo_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   Call gErrhandler.LogError(MODULE_NAME, "mskDocDateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF1281_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not ValidateForm Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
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
   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If grdData.ItemCount < 1 Then GoTo BEFORE_EXIT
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

End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim RowCount As Integer
Dim pdata() As String
Dim cls As clsPipeData

Dim i As Integer
Dim j As Integer

LoadData = False

Dim sF1281 As String
Dim sDocNo As String
Dim sDocDateFr As String
Dim sDocDateTo As String
Dim sReceiveDateFr As String
Dim sReceiveDateTo As String
Dim strDocStatus As String
Dim sMethodType As String
Dim sDocType As String

   mCArray.Clear
   mCGridEx.Rebind

   sServiceName = "A4_LstOffEqForReg"
   
   sF1281 = txtF1281.Text
   sDocNo = txtDocNo.Text
   sDocDateFr = DateDMY2YMD(mskDocDateFr.Text)
   sDocDateTo = DateDMY2YMD(mskDocDateTo.Text)

   sReceiveDateFr = DateDMY2YMD(mskDateFr.Text)
   sReceiveDateTo = DateDMY2YMD(mskDateTo.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F128_1_NO", sF1281) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_DATE_FR", sDocDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_DATE_TO", sDocDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE_FR", sReceiveDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE_TO", sReceiveDateTo) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Set cls = New clsPipeData
   ReDim pdata(GRID_DATA.COL_COUNT) As String

   With cls

      Call .init(gSaSc, ColumnPipe, RowCount, GRID_DATA.COL_COUNT, rcode)
      Call .SetValue(GRID_DATA.COL_DOC_TYPE, "DOC_TYPE")
      Call .SetValue(GRID_DATA.COL_F128_1_NO, "F128_1_NO")
      Call .SetValue(GRID_DATA.COL_REC_PERIOD_NO, "REC_PERIOD_NO")
      Call .SetValue(GRID_DATA.COL_RECEIVE_DATE, "RECEIVE_DATE")
      Call .SetValue(GRID_DATA.COL_REF_DOC_NO, "REF_DOC_NO")
      Call .SetValue(GRID_DATA.COL_REF_DOC_DATE, "REF_DOC_DATE")
      Call .SetValue(GRID_DATA.COL_RECEIVE_METHOD, "RECEIVE_METHOD")
      Call .SetValue(GRID_DATA.COL_F128_1_ID, "F128_1_ID")
      Call .SetValue(GRID_DATA.COL_ORG_ID, "ORG_ID")
      Call .SetValue(GRID_DATA.COL_F128_ID, "F128_ID")
      Call .SetValue(GRID_DATA.COL_F109_ID, "F109_ID")
      Call .SetValue(GRID_DATA.COL_ORG_CODE, "ORG_CODE")
      Call .SetValue(GRID_DATA.COL_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(GRID_DATA.COL_ORG_NAME, "ORG_NAME")
      Call .SetValue(GRID_DATA.COL_SELLER_NAME, "SELLER_NAME")
      Call .SetValue(GRID_DATA.COL_SELLER_ADDRESS, "SELLER_ADDRESS")
      Call .SetValue(GRID_DATA.COL_SELLER_TEL_NO, "COL_SELLER_TEL_NO")

      For i = 0 To RowCount - 1
      
            For j = 0 To GRID_DATA.COL_COUNT - 1
               Select Case j
                  Case GRID_DATA.COL_SEQ
                       pdata(j) = Format_Number(i + 1, 0)
                  
                  Case GRID_DATA.COL_RECEIVE_DATE _
                     , GRID_DATA.COL_REF_DOC_DATE
                     
                     pdata(j) = ThaiDate(.GetValue(j))
                  
                  Case GRID_DATA.COL_DOC_TYPE
                        sDocType = .GetValue(j)
                        If sDocType = "02" Then
                            sDocType = "ใบสั่งซื้อสั่งจ้าง"
                        ElseIf sDocType = "03" Then
                            sDocType = "สัญญาซื้อขาย"
                        Else
                            sDocType = ""
                        End If
                        pdata(j) = sDocType
                        
                  Case GRID_DATA.COL_RECEIVE_METHOD
                        sMethodType = .GetValue(j)
                        If sMethodType = "1" Then
                            sMethodType = "ตกลงราคา"
                        ElseIf sMethodType = "2" Then
                            sMethodType = "สอบราคา"
                        ElseIf sMethodType = "3" Then
                            sMethodType = "ประกวดราคา"
                        ElseIf sMethodType = "4" Then
                            sMethodType = "วิธีพิเศษ"
                        Else
                            sMethodType = ""
                        End If
                        pdata(j) = sMethodType
                  
                  Case Else
                        pdata(j) = .GetValue(j)
                        
               End Select
               
            Next j
            pdata(GRID_DATA.COL_ORG) = pdata(GRID_DATA.COL_ORG_CODE) & "-" _
                                       & pdata(GRID_DATA.COL_SUBCODE) & Space(1) _
                                       & pdata(GRID_DATA.COL_ORG_NAME)
            pdata(GRID_DATA.COL_SELLER) = pdata(GRID_DATA.COL_SELLER_NAME) & Space(1) _
                                          & pdata(GRID_DATA.COL_SELLER_ADDRESS) & Space(1) _
                                          & pdata(GRID_DATA.COL_SELLER_TEL_NO)
         mCArray.Add pdata
      Next i

   End With

   Set cls = Nothing
   
   mCGridEx.Rebind
   
   LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

