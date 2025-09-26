VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS414s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลเอกสารยืนยันปรับปรุงสินทรัพย์ กลุ่มอาคารสถานที่ กรณีต่อเติมอาคาร [ACCS414s]"
   ClientHeight    =   6765
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10575
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6765
   ScaleWidth      =   10575
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1875
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   10515
      Begin VB.CommandButton cmdRegDoc_no 
         Caption         =   "..."
         Height          =   315
         Left            =   4470
         TabIndex        =   22
         Top             =   990
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   1
         Left            =   6120
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   630
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   3
         Left            =   6120
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   1365
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   2
         Left            =   4050
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1365
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   0
         Left            =   4050
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   630
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8880
         TabIndex        =   4
         Top             =   285
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8895
         TabIndex        =   3
         Top             =   660
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtRegDocNo 
         Height          =   315
         Left            =   2865
         TabIndex        =   9
         Top             =   1005
         Width           =   1560
         _ExtentX        =   2752
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxLength       =   20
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   2865
         TabIndex        =   10
         Top             =   630
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   2
         Left            =   2865
         TabIndex        =   11
         Top             =   1365
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   4920
         TabIndex        =   12
         Top             =   630
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   3
         Left            =   4920
         TabIndex        =   13
         Top             =   1365
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   2865
         TabIndex        =   14
         Top             =   270
         Width           =   1560
         _ExtentX        =   2752
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxLength       =   20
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
      Begin VB.Label Label113 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   330
         Index           =   1
         Left            =   4440
         TabIndex        =   20
         Top             =   675
         Width           =   420
      End
      Begin VB.Label Label112 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   330
         Index           =   1
         Left            =   4440
         TabIndex        =   19
         Top             =   1410
         Width           =   420
      End
      Begin VB.Label lblRegDocDate 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสารลงทะเบียนคุม"
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   465
         TabIndex        =   18
         Top             =   1410
         Width           =   2280
      End
      Begin VB.Label lblDocDate 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสารปรับปรุงสินทรัพย์"
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   555
         TabIndex        =   17
         Top             =   675
         Width           =   2190
      End
      Begin VB.Label lblRegDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่เอกสารลงทะเบียนคุม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   900
         TabIndex        =   16
         Top             =   1050
         Width           =   1845
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่เอกสารปรับปรุงสินทรัพย์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   660
         TabIndex        =   15
         Top             =   315
         Width           =   2085
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   6345
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9285
      TabIndex        =   0
      Top             =   6345
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4425
      Left            =   0
      TabIndex        =   21
      Top             =   1830
      Width           =   10515
      _ExtentX        =   18547
      _ExtentY        =   7805
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS414s.frx":0000
      FormatStyle(2)  =   "frmACCS414s.frx":015C
      FormatStyle(3)  =   "frmACCS414s.frx":020C
      FormatStyle(4)  =   "frmACCS414s.frx":02C0
      FormatStyle(5)  =   "frmACCS414s.frx":0398
      FormatStyle(6)  =   "frmACCS414s.frx":0450
      FormatStyle(7)  =   "frmACCS414s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS414s.frx":0550
   End
End
Attribute VB_Name = "frmACCS414s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS414s"
Private Const SCREEN_ID = "ACCS414s"
Private Const TITLE_NAME = "ค้นหา เอกสารปรับปรุงสินทรัพย์ กลุ่มอาคารสถานที่ กรณีต่อเติมอาคาร"

Private Enum COL
   C_DOC_NO
   C_DOC_DATE
   C_REG_DOC_NO
   C_REG_DOC_DATE
   C_DOC_TYPE
   C_QUANTITY
   C_DOC_STATUS
   C_ADJ_REASON
   C_ADJ_ASSET_DOC_ID
   C_COUNT
End Enum

Private mDocNo As String
Private m_Cancel As Boolean
Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle
        SelectCancel = m_Cancel
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Public Property Get P_DOC_NO() As String
On Error GoTo ErrHandle
        P_DOC_NO = mDocNo
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   mCArray.Clear
   mCGridEX.Rebind
   mLock.UnlockUI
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


Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount <> 0 Then
      m_Cancel = False
      Unload Me
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdChoose_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDatePeriod_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(mskDate.Item(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate.Item(Index).Enabled Then mskDate.Item(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   Call ClickCalendar(mskDate(Index))
   mLock.UnlockUI
   If mskDate(Index).Visible And mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   Call ClearField
   If grdData.RowCount <= 0 Then
      grdData.Enabled = False
      cmdSelect.Enabled = False
   Else
      grdData.Enabled = True
      cmdSelect.Enabled = True
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   m_Cancel = True
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRegDoc_no_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frmSearch As frmACCS403s
   
   Set frmSearch = New frmACCS403s
   Load frmSearch
   frmSearch.show vbModal
   
   If Not frmSearch.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtRegDocNo.Text = frmSearch.P_REG_DOC_NO
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRegDoc_no_Click")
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
   If Not validateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   If grdData.RowCount <= 0 Then
      grdData.Enabled = False
      cmdSelect.Enabled = False
   Else
      grdData.Enabled = True
      cmdSelect.Enabled = True
   End If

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

Private Function validateData() As Boolean
On Error GoTo ErrHandle
Dim enErrType As Enum_ErrorType
validateData = False
   
 If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblDocDate.Caption & "(จาก)", lblDocDate.Caption & "(ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(0).Enabled Then
               mskDate(0).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(1).Enabled Then
               mskDate(1).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   
  If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), lblRegDocDate.Caption & "(จาก)", lblRegDocDate.Caption & "(ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(2).Enabled Then
               mskDate(2).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(3).Enabled Then
               mskDate(3).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If

validateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   
   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   mDocNo = mCArray(grdData.row, COL.C_DOC_NO)
   m_Cancel = False
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Dim errcode As Long
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   Call CenterForm(Me)
   Call InitCtrlProperty
   If grdData.RowCount <= 0 Then
      grdData.Enabled = False
      cmdSelect.Enabled = False
   Else
      grdData.Enabled = True
      cmdSelect.Enabled = True
   End If
   m_Cancel = True
   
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

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetSmartTextBoxProperty(txtDocNo, TabIndex, , , gMaxLengthDocNo)
   
   Call SetMskEdBoxProperty(mskDate(0), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(0), TabIndex)
   
   Call SetMskEdBoxProperty(mskDate(1), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(1), TabIndex)
   
   Call SetCtrlProperty(txtRegDocNo, TabIndex)
   Call SetSmartTextBoxProperty(txtRegDocNo, TabIndex, , , gMaxLengthDocNo)
   Call SetCtrlProperty(cmdRegDoc_no, TabIndex)
   
   Call SetMskEdBoxProperty(mskDate(2), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(2), TabIndex)
   
   Call SetMskEdBoxProperty(mskDate(3), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(3), TabIndex)
   
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdClear, TabIndex)
   
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetCtrlProperty(cmdSelect, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdData, False, True, True)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารปรับปรุงสินทรัพย์", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสารปรับปรุงสินทรัพย์", 5, jgexAlignCenter)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารลงทะเบียนคุม", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสารลงทะเบียนคุม", 5, jgexAlignCenter)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเอกสารอ้างอิง", 9, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนรายการ", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สาเหตุที่ปรับปรุง", 6, jgexAlignLeft)

m_TotalWidth = 22
   
Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 75)

Call mCArray.init(COL.C_COUNT)
Call mCGridEX.InitObject(grdData, mCArray, , False)

mCGridEX.AutoSortColumn = False
mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next
      
   Call ClearGrid
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS414s = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pData() As String
Dim cls As clsPipeData
Dim i As Long
LoadData = False

Dim sRegDocNo As String
Dim sDocNo As String
Dim sDocDateFr As String
Dim sDocDateTo As String
Dim sRegDocDateFr As String
Dim sRegDocDateTo As String
Dim sServiceName As String
   mCArray.Clear
   mCGridEX.Rebind
   
   sServiceName = "A4_SrhAdjAssetDoc"
   
   sDocNo = txtDocNo.Text
   sDocDateFr = DateDMY2YMD(mskDate(0).Text)
   sDocDateTo = DateDMY2YMD(mskDate(1).Text)
   sRegDocNo = txtRegDocNo.Text
   sRegDocDateFr = DateDMY2YMD(mskDate(2).Text)
   sRegDocDateTo = DateDMY2YMD(mskDate(3).Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", A4_SERVICE_OPTION_E) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEARCH_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not sDocNo = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   End If
   
   If Not sDocDateFr = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_DATE", sDocDateFr) Then GoTo BEFORE_EXIT
   End If
   
   If Not sDocDateTo = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_DATE", sDocDateTo) Then GoTo BEFORE_EXIT
   End If
   
   If Not sRegDocNo = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REG_DOC_NO", sRegDocNo) Then GoTo BEFORE_EXIT
   End If
   
   If Not sRegDocDateFr = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_REG_DOC_DATE", sRegDocDateFr) Then GoTo BEFORE_EXIT
   End If
   
   If Not sRegDocDateTo = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_REG_DOC_DATE", sRegDocDateTo) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Set cls = New clsPipeData
   ReDim pData(COL.C_COUNT) As String
   
   With cls
   
      Call .init(gSaSc, columnpipe, RowCount, COL.C_COUNT, rcode)
      Call .SetValue(COL.C_DOC_NO, "DOC_NO")
      Call .SetValue(COL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(COL.C_REG_DOC_NO, "REG_DOC_NO")
      Call .SetValue(COL.C_REG_DOC_DATE, "REG_DOC_DATE")
      Call .SetValue(COL.C_DOC_TYPE, "DOC_TYPE")
      Call .SetValue(COL.C_DOC_STATUS, "DOC_STATUS")
      Call .SetValue(COL.C_ADJ_REASON, "ADJ_REASON")
      Call .SetValue(COL.C_QUANTITY, "QUANTITY")
      Call .SetValue(COL.C_ADJ_ASSET_DOC_ID, "ADJ_ASSET_DOC_ID")
      
      For i = 0 To RowCount - 1
         pData(COL.C_DOC_NO) = .GetValue(COL.C_DOC_NO)
         pData(COL.C_DOC_DATE) = ThaiDate(.GetValue(COL.C_DOC_DATE))
         pData(COL.C_REG_DOC_NO) = .GetValue(COL.C_REG_DOC_NO)
         pData(COL.C_REG_DOC_DATE) = ThaiDate(.GetValue(COL.C_REG_DOC_DATE))
         
         pData(COL.C_DOC_TYPE) = .GetValue(COL.C_DOC_TYPE)
         If pData(COL.C_DOC_TYPE) = A4_DOC_TYPE_01 Then
            pData(COL.C_DOC_TYPE) = A4_DOC_TYPE_01_DESC
         ElseIf pData(COL.C_DOC_TYPE) = A4_DOC_TYPE_02 Then
            pData(COL.C_DOC_TYPE) = A4_DOC_TYPE_02_DESC
         ElseIf pData(COL.C_DOC_TYPE) = A4_DOC_TYPE_03 Then
            pData(COL.C_DOC_TYPE) = A4_DOC_TYPE_03_DESC
         End If
         
         pData(COL.C_DOC_STATUS) = .GetValue(COL.C_DOC_STATUS)
         If pData(COL.C_DOC_STATUS) = A4_DOC_STATUS_C Then
            pData(COL.C_DOC_STATUS) = A4_DOC_STATUS_C_DESC
         ElseIf pData(COL.C_DOC_STATUS) = A4_DOC_STATUS_O Then
            pData(COL.C_DOC_STATUS) = A4_DOC_STATUS_O_DESC
         ElseIf pData(COL.C_DOC_STATUS) = A4_DOC_STATUS_S Then
            pData(COL.C_DOC_STATUS) = A4_DOC_STATUS_S_DESC
         ElseIf pData(COL.C_DOC_STATUS) = A4_DOC_STATUS_N Then
            pData(COL.C_DOC_STATUS) = A4_DOC_STATUS_N_DESC
         End If
         
         pData(COL.C_ADJ_REASON) = .GetValue(COL.C_ADJ_REASON)
         pData(COL.C_QUANTITY) = .GetValue(COL.C_QUANTITY)
         pData(COL.C_ADJ_ASSET_DOC_ID) = .GetValue(COL.C_ADJ_ASSET_DOC_ID)
         mCArray.Add pData
      Next i
   End With
   
   Set cls = Nothing
   mCGridEX.Rebind

LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   mDocNo = mCArray(grdData.row, COL.C_DOC_NO)
   m_Cancel = False
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRegDocNo_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRegDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



