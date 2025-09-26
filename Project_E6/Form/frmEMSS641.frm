VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS641 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5925
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9120
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   9120
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox picstatus 
      Appearance      =   0  'Flat
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12015
      TabIndex        =   13
      Top             =   8220
      Width           =   12015
      Begin VB.PictureBox txtStaVersion 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   17
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaScreenNo 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   16
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtDateTime 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   15
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   14
         Top             =   0
         Width           =   1000
      End
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยัน"
      Enabled         =   0   'False
      Height          =   375
      Left            =   90
      TabIndex        =   10
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7785
      TabIndex        =   11
      Top             =   5445
      Width           =   1230
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   5295
      Left            =   75
      TabIndex        =   0
      Top             =   60
      Width           =   8955
      Begin VB.CommandButton cmdDecrease 
         Caption         =   "<"
         Enabled         =   0   'False
         Height          =   375
         Left            =   4095
         TabIndex        =   7
         Top             =   3105
         Width           =   720
      End
      Begin VB.CommandButton cmdIncrease 
         Caption         =   ">"
         Height          =   375
         Left            =   4095
         TabIndex        =   6
         Top             =   2460
         Width           =   720
      End
      Begin VB.CommandButton cmdIncreaseAll 
         Caption         =   ">>"
         Height          =   375
         Left            =   4095
         TabIndex        =   5
         Top             =   2040
         Width           =   720
      End
      Begin VB.CommandButton cmdDecreaseAll 
         Caption         =   "<<"
         Enabled         =   0   'False
         Height          =   375
         Left            =   4095
         TabIndex        =   8
         Top             =   3525
         Width           =   720
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   2475
         TabIndex        =   2
         Top             =   270
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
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
      Begin GridEX20.GridEX GrdEX1 
         Height          =   4125
         Left            =   75
         TabIndex        =   4
         Top             =   1035
         Width           =   4005
         _ExtentX        =   7064
         _ExtentY        =   7276
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS641.frx":0000
         FormatStyle(2)  =   "frmEMSS641.frx":015C
         FormatStyle(3)  =   "frmEMSS641.frx":020C
         FormatStyle(4)  =   "frmEMSS641.frx":02C0
         FormatStyle(5)  =   "frmEMSS641.frx":0398
         FormatStyle(6)  =   "frmEMSS641.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS641.frx":0530
      End
      Begin GridEX20.GridEX GrdEX2 
         Height          =   4125
         Left            =   4845
         TabIndex        =   9
         Top             =   1035
         Width           =   4005
         _ExtentX        =   7064
         _ExtentY        =   7276
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS641.frx":0708
         FormatStyle(2)  =   "frmEMSS641.frx":0864
         FormatStyle(3)  =   "frmEMSS641.frx":0914
         FormatStyle(4)  =   "frmEMSS641.frx":09C8
         FormatStyle(5)  =   "frmEMSS641.frx":0AA0
         FormatStyle(6)  =   "frmEMSS641.frx":0B58
         ImageCount      =   0
         PrinterProperties=   "frmEMSS641.frx":0C38
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ค้นหาเลขที่ใบเบิก พ.20"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   645
         TabIndex        =   1
         Top             =   330
         Width           =   1635
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารรอการจัดทำใบขอซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   975
         TabIndex        =   3
         Top             =   735
         Width           =   1920
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารในการจัดทำใบขอซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6075
         TabIndex        =   12
         Top             =   735
         Width           =   1950
      End
   End
End
Attribute VB_Name = "frmEMSS641"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS641"
Private Const FORM_TITLE = "ใบเบิก พ.20"
Private Const SCREEN_ID = "EMSS641"

Private Const CONST_COL_COUNT = 4

Private Const CONST_F020_ID = 0
Private Const CONST_F020_NO = 1
Private Const CONST_F020_DATE = 2
Private Const CONST_DOC_STATUS = 3

Private mLock As clsLockUI
Private mCArray1 As CgrdArray, OldmCArray1 As CgrdArray
Private mCArray2 As CgrdArray, OldmCArray2 As CgrdArray
Private mCGridEx1 As CGridEX, mCGridEx2 As CGridEX

Private mDialogResult As VbMsgBoxResult

Public Property Set gArrayF020_Left(pArray As CgrdArray)
   Set mCArray1 = pArray
End Property

Public Property Set gArrayF020_Right(pArray As CgrdArray)
   Set mCArray2 = pArray
End Property

Public Property Get DialogResult() As VbMsgBoxResult
   DialogResult = mDialogResult
End Property

Private Sub Form_Load()
On Error GoTo ErrHandle

   mDialogResult = vbCancel

   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetButton_UI
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   
   Call InitGrdEx1
   Call InitGrdEx2
   Call SaveOld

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
Private Sub GrdEX1_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If GrdEX1.row <= 0 Then GoTo BEFORE_EXIT
   If Not Choose_ToRightGrid Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GrdEX1_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GrdEX2_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If GrdEX2.row <= 0 Then GoTo BEFORE_EXIT
   If Not Choose_ToLeftGrid Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GrdEX2_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub cmdDecrease_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Choose_ToLeftGrid Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDecrease_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDecreaseAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Choose_ToLeftGrid_All Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDecreaseAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIncrease_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not Choose_ToRightGrid Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIncrease_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIncreaseAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Choose_ToRightGrid_All Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIncreaseAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub







Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   Call GetOld
   
   Me.Hide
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

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray2.ItemCount <= 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ใบเบิก พ.20", "กรุณาเลือก"), , vbExclamation, MSG_TITLE_INFORMATION)
      cmdConfirm.enabled = False
      mLock.UnlockUI
      GrdEX1.SetFocus
      GoTo BEFORE_EXIT
   End If

   Me.Hide
   mDialogResult = vbOK

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub








Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRemark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtRemark_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtRemark_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If mCArray1.ItemCount = 0 Then KeyCode = 0: GoTo BEFORE_EXIT
      SendKeys "{TAB}"
      KeyCode = 0
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
Dim sDatasearch As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray1.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   If KeyCode <> 13 Then
      sDatasearch = Trim$(txtRemark.Text)
      GrdEX1.row = mCArray1.FindPattern(1, sDatasearch)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub





Private Sub SetButton_UI()
On Error GoTo ErrHandle

   Call CenterForm(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_UI")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrdEx1()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GrdEX1, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสใบเบิก พ.20", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก พ.20", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
   m_TotalWidth = 7
   
   Call CrateGrid(GrdEX1, m_GXColumns, m_TotalWidth)

   Set mCGridEx1 = New CGridEX
   Call mCArray1.Init(CONST_COL_COUNT)
   Call mCGridEx1.InitObject(GrdEX1, mCArray1, , False)
  
   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = False
   mCGridEx1.Rebind
   GrdEX1.ColumnAutoResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdEx1")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrdEx2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GrdEX2, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสใบเบิก - จ่ายอะไหล่", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก - จ่ายอะไหล่", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
   m_TotalWidth = 7

   Call CrateGrid(GrdEX2, m_GXColumns, m_TotalWidth)

   Set mCGridEx2 = New CGridEX
   Call mCArray2.Init(CONST_COL_COUNT)
   Call mCGridEx2.InitObject(GrdEX2, mCArray2, , False)
  
   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = False
   mCGridEx2.Rebind
   GrdEX2.ColumnAutoResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdEx2")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SaveOld()
On Error GoTo ErrHandle
Dim pData() As String
Dim i As Long
Dim j As Long

   Set OldmCArray1 = New CgrdArray
   Set OldmCArray2 = New CgrdArray
   
   Call OldmCArray1.Init(CONST_COL_COUNT)
   Call OldmCArray2.Init(CONST_COL_COUNT)
   
   If mCArray1.ItemCount > 0 Then
      ReDim pData(CONST_COL_COUNT - 1)
      For i = 1 To mCArray1.ItemCount
         For j = 0 To CONST_COL_COUNT - 1
            pData(j) = mCArray1.data(i, j)
         Next
         OldmCArray1.Add pData
      Next
   End If
   
   If mCArray2.ItemCount > 0 Then
      ReDim pData(CONST_COL_COUNT - 1)
      For i = 1 To mCArray2.ItemCount
         For j = 0 To CONST_COL_COUNT - 1
            pData(j) = mCArray2.data(i, j)
         Next
         OldmCArray2.Add pData
      Next
   End If
   Call ChkGridEmpty
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetOld()
On Error GoTo ErrHandle
Dim pData() As String
Dim i As Integer
Dim j As Integer

   mCArray1.Clear
   mCArray2.Clear
   
   If OldmCArray1.ItemCount > 0 Then
      ReDim pData(CONST_COL_COUNT - 1)
      For i = 1 To OldmCArray1.ItemCount
         For j = 0 To CONST_COL_COUNT - 1
            pData(j) = OldmCArray1.data(i, j)
         Next
         mCArray1.Add pData
      Next
   End If
   
   If OldmCArray2.ItemCount > 0 Then
      ReDim pData(CONST_COL_COUNT - 1)
      For i = 1 To OldmCArray2.ItemCount
         For j = 0 To CONST_COL_COUNT - 1
            pData(j) = OldmCArray2.data(i, j)
         Next
         mCArray2.Add pData
      Next
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Choose_ToRightGrid() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim i As Long
Dim k As Long

   If GrdEX1.Rowcount <= 0 Then GoTo BEFORE_EXIT
   k = GrdEX1.RowIndex(GrdEX1.row)
   ReDim pData(CONST_COL_COUNT - 1)
   For i = 0 To CONST_COL_COUNT - 1
      pData(i) = mCArray1.data(k, i)
   Next
   mCArray2.Add pData
   mCGridEx2.Rebind
   
   mCArray1.Remove k
   mCGridEx1.Rebind
   
   Call ChkGridEmpty
   
   Choose_ToRightGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Choose_ToRightGrid")
   Err.Raise gErrhandler.LastErrNo, "Choose_ToRightGrid", gErrhandler.LastErrMsg
End Function

Private Function Choose_ToRightGrid_All() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim i As Long
Dim k As Long

   ReDim pData(CONST_COL_COUNT - 1)
   Do While mCArray1.ItemCount > 0
      k = 1
      For i = 0 To CONST_COL_COUNT - 1
         pData(i) = mCArray1.data(k, i)
      Next
      mCArray2.Add pData
      mCArray1.Remove k
   Loop
   
   mCGridEx2.Rebind
   mCGridEx1.Rebind

   Call ChkGridEmpty
   Choose_ToRightGrid_All = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Choose_ToRightGrid_All")
   Err.Raise gErrhandler.LastErrNo, "Choose_ToRightGrid_All", gErrhandler.LastErrMsg
End Function

Private Function Choose_ToLeftGrid() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim i As Long
Dim k As Long

   If GrdEX2.Rowcount <= 0 Then GoTo BEFORE_EXIT
   k = GrdEX2.RowIndex(GrdEX2.row)
   
   ReDim pData(CONST_COL_COUNT - 1)
   For i = 0 To CONST_COL_COUNT - 1
      pData(i) = mCArray2.data(k, i)
   Next
   mCArray1.Add pData
   mCGridEx1.Rebind
   
   mCArray2.Remove k
   mCGridEx2.Rebind
   Call ChkGridEmpty
   Choose_ToLeftGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Choose_ToLeftGrid")
   Err.Raise gErrhandler.LastErrNo, "Choose_ToLeftGrid", gErrhandler.LastErrMsg
End Function

Private Function Choose_ToLeftGrid_All() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim i As Integer
Dim k As Integer

   ReDim pData(CONST_COL_COUNT - 1)
   Do While mCArray2.ItemCount > 0
      k = 1
      For i = 0 To CONST_COL_COUNT - 1
         pData(i) = mCArray2.data(k, i)
      Next
      mCArray1.Add pData
      mCArray2.Remove k
   Loop

   mCGridEx1.Rebind
   mCGridEx2.Rebind
   Call ChkGridEmpty
   Choose_ToLeftGrid_All = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Choose_ToLeftGrid_All")
   Err.Raise gErrhandler.LastErrNo, "Choose_ToLeftGrid_All", gErrhandler.LastErrMsg
End Function

Private Function ChkGridEmpty()
On Error GoTo ErrHandle
   
   cmdDecrease.enabled = False
   cmdDecreaseAll.enabled = False
   cmdIncrease.enabled = False
   cmdIncreaseAll.enabled = False
      
   If mCArray1.ItemCount > 0 Then
      cmdIncrease.enabled = True
      cmdIncreaseAll.enabled = True
   End If
   If mCArray2.ItemCount > 0 Then
      cmdDecrease.enabled = True
      cmdDecreaseAll.enabled = True
      cmdConfirm.enabled = True
   Else
      cmdConfirm.enabled = False
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkGridEmpty")
   Err.Raise gErrhandler.LastErrNo, "ChkGridEmpty", gErrhandler.LastErrMsg
End Function
