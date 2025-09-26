VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA66s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลการประกวดราคา [frmEMSSA66s]"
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
      Begin EMS.SmartTextBox txtF101No 
         Height          =   315
         Left            =   2010
         TabIndex        =   16
         Top             =   1030
         Width           =   2500
         _extentx        =   4419
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSA66s.frx":0000
         textfont        =   "frmEMSSA66s.frx":002C
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   6810
         TabIndex        =   13
         Top             =   660
         Width           =   1215
      End
      Begin VB.CommandButton cmdSerch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6810
         TabIndex        =   12
         Top             =   270
         Width           =   1215
      End
      Begin VB.CheckBox chkQualify 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ได้ผู้ประกวดราคาแล้ว"
         Height          =   255
         Left            =   4860
         TabIndex        =   11
         Top             =   310
         Width           =   1860
      End
      Begin VB.CommandButton cmdDateFr 
         Height          =   315
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton cmdDateTo 
         Height          =   315
         Left            =   5250
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin EMS.SmartTextBox txtTenderNo 
         Height          =   315
         Left            =   2010
         TabIndex        =   4
         Top             =   280
         Width           =   2500
         _extentx        =   4419
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSA66s.frx":0058
         textfont        =   "frmEMSSA66s.frx":0084
      End
      Begin MSMask.MaskEdBox mskDateFr 
         Height          =   315
         Left            =   2010
         TabIndex        =   7
         Top             =   660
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
         Left            =   4140
         TabIndex        =   8
         Top             =   660
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblF101 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิง พ.1-01 เลขที่"
         Height          =   195
         Left            =   630
         TabIndex        =   15
         Top             =   1090
         Width           =   1305
      End
      Begin VB.Label lblDateFr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         Height          =   195
         Left            =   1245
         TabIndex        =   10
         Top             =   720
         Width           =   690
      End
      Begin VB.Label lblDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   3885
         TabIndex        =   9
         Top             =   720
         Width           =   180
      End
      Begin VB.Label lblTender 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่โครงการ"
         Height          =   195
         Left            =   960
         TabIndex        =   3
         Top             =   340
         Width           =   975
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
      TabIndex        =   14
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
      FormatStyle(1)  =   "frmEMSSA66s.frx":00B0
      FormatStyle(2)  =   "frmEMSSA66s.frx":020C
      FormatStyle(3)  =   "frmEMSSA66s.frx":02BC
      FormatStyle(4)  =   "frmEMSSA66s.frx":0394
      FormatStyle(5)  =   "frmEMSSA66s.frx":044C
      FormatStyle(6)  =   "frmEMSSA66s.frx":052C
      FormatStyle(7)  =   "frmEMSSA66s.frx":054C
      ImageCount      =   0
      PrinterProperties=   "frmEMSSA66s.frx":0600
   End
End
Attribute VB_Name = "frmEMSSA66s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSSA66s"
Private Const FORM_TITLE = "ข้อมูลผลการประกวดราคาฯ"
Private Const SCREEN_ID = "EMSSA66s"

'Private tender_service As clsTender_DAO
'Private tender_data As clsTender_DTO

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mLock As clsLockUI

Private blnConfirm As Boolean
Private mTenderNo As String

Private Enum GRID_DATA
   COL_TENDER_ID = 0
   COL_TENDER_NO
   COL_TENDER_NAME
   COL_TENDER_DATE
   COL_F101_NO
   count_col
End Enum

Private Enum TYPE_UI
   ALL = 0
   Grid
End Enum

Public Property Get GET_TENDER_NO() As String
   GET_TENDER_NO = mTenderNo
End Property

Public Property Get GET_CONFIRM() As Boolean
   GET_CONFIRM = blnConfirm
End Property

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
'   Me.Caption = FORM_TITLE & " [" & Format_ScreenNo(SCREEN_ID, gCurrAppPartType) & "]"
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
'   Set tender_service = New clsTender_DAO
'   Set tender_data = New clsTender_DTO
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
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

Private Sub InitGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่โครงการ", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อโครงการ", 25, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิง พ.1-01 เลขที่", 30, jgexAlignLeft)

   m_TotalWidth = 100
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 310)
   Call mCArray.init(GRID_DATA.count_col)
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
   
   txtTenderNo.tabIndex = tabIndex: tabIndex = tabIndex + 1
   chkQualify.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtF101No.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   mskDateFr.tabIndex = tabIndex: tabIndex = tabIndex + 1
   mskDateTo.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdDateFr.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdDateTo.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdSerch.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdClear.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   grdData.tabIndex = tabIndex: tabIndex = tabIndex + 1

   cmdSelect.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdExit.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   txtTenderNo.MaxLength = 50
   txtF101No.MaxLength = 20
   
   cmdDateFr.Picture = LoadResPicture("CALENDAR", 0)
   cmdDateTo.Picture = LoadResPicture("CALENDAR", 0)
   
   txtTenderNo.TabStop = True
   chkQualify.TabStop = True
   txtF101No.TabStop = True
   
   mskDateFr.TabStop = True
   mskDateTo.TabStop = True
   cmdDateFr.TabStop = True
   cmdDateTo.TabStop = True
   
   cmdSerch.TabStop = True
   cmdClear.TabStop = True
   
   cmdSelect.TabStop = True
   cmdExit.TabStop = True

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

'   tender_data.SET_TENDER_NO = txtTenderNo.Text
'   tender_data.SET_F101_NO = txtF101No.Text
'   tender_data.SET_FLAG_QUALIFY = IIf(chkQualify.value <> 0, FLAG_Y, FLAG_N)
'   tender_data.SET_TENDER_DATE_FR = DateDMY2YMD(mskDateFr.Text)
'   tender_data.SET_TENDER_DATE_TO = DateDMY2YMD(mskDateTo.Text)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SETUI()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim pData() As String

   mCArray.Clear
'   For i = 1 To tender_data.GET_ARRAY_M.ItemCount
'      If Not tender_data.GetRowDataDetail(0, pData, i) Then Exit For
'      pData(GRID_DATA.COL_TENDER_DATE) = ThaiDate(pData(GRID_DATA.COL_TENDER_DATE))
'      If Not mCArray.Add(pData) Then
'         GoTo BEFORE_EXIT
'      End If
'   Next

   ReDim pData(GRID_DATA.count_col - 1) As String
   pData(GRID_DATA.COL_TENDER_ID) = "1"
   pData(GRID_DATA.COL_TENDER_NO) = "(งท.) 240/60/2359"
   pData(GRID_DATA.COL_TENDER_NAME) = "จัดซื้อเครื่องใช้สำนักงาน ประจำปีงบประมาณ 2561"
   pData(GRID_DATA.COL_TENDER_DATE) = BCDate("14/11/2017")
   pData(GRID_DATA.COL_F101_NO) = "(งท.) 240/60/2359"
   If Not mCArray.Add(pData) Then
      GoTo BEFORE_EXIT
   End If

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
         txtTenderNo.Text = ""
         txtF101No.Text = ""
         chkQualify.value = 0
         mskDateFr = gConstMskDate
         mskDateTo = gConstMskDate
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
   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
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
   mTenderNo = mCArray.data(grdData.row, GRID_DATA.COL_TENDER_NO)
   Call Unload(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub txtTenderNo_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtTenderNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101No_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtF101No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkQualify_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "chkQualify_Click")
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

Private Sub cmdSerch_Click()
 On Error GoTo ErrHandle
   If Not mLock.lockUI Then Exit Sub
   
   If Not ValidateForm Then GoTo BEFORE_EXIT
   
   Call GetUI
   
'   If Not tender_service.LstTender(tender_data) Then GoTo BEFORE_EXIT
   
   
   Call SETUI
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

Private Sub Form_Unload(CANCEL As Integer)
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
'   Set tender_service = Nothing
'   Set tender_data = Nothing
End Sub

