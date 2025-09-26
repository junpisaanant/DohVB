VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB03p 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ใบเบิกภายในศูนย์เครื่องจักรกล"
   ClientHeight    =   5895
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9075
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5895
   ScaleWidth      =   9075
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   5295
      Left            =   75
      TabIndex        =   14
      Top             =   90
      Width           =   8955
      Begin VB.CommandButton btnBwdAll 
         Caption         =   "<<"
         Enabled         =   0   'False
         Height          =   375
         Left            =   4095
         TabIndex        =   5
         Top             =   3525
         Width           =   720
      End
      Begin VB.CommandButton btnFwdAll 
         Caption         =   ">>"
         Height          =   375
         Left            =   4095
         TabIndex        =   2
         Top             =   2040
         Width           =   720
      End
      Begin VB.CommandButton btnFwd 
         Caption         =   ">"
         Height          =   375
         Left            =   4095
         TabIndex        =   3
         Top             =   2460
         Width           =   720
      End
      Begin VB.CommandButton btnBwd 
         Caption         =   "<"
         Enabled         =   0   'False
         Height          =   375
         Left            =   4095
         TabIndex        =   4
         Top             =   3105
         Width           =   720
      End
      Begin EMS.SmartTextBox txtSearch 
         Height          =   315
         Left            =   2475
         TabIndex        =   0
         Top             =   300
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
      Begin GridEX20.GridEX grdDataL 
         Height          =   4125
         Left            =   75
         TabIndex        =   1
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
         FormatStyle(1)  =   "frmEMSSB03p.frx":0000
         FormatStyle(2)  =   "frmEMSSB03p.frx":015C
         FormatStyle(3)  =   "frmEMSSB03p.frx":020C
         FormatStyle(4)  =   "frmEMSSB03p.frx":02C0
         FormatStyle(5)  =   "frmEMSSB03p.frx":0398
         FormatStyle(6)  =   "frmEMSSB03p.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB03p.frx":0530
      End
      Begin GridEX20.GridEX grdDataR 
         Height          =   4125
         Left            =   4845
         TabIndex        =   6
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
         FormatStyle(1)  =   "frmEMSSB03p.frx":0708
         FormatStyle(2)  =   "frmEMSSB03p.frx":0864
         FormatStyle(3)  =   "frmEMSSB03p.frx":0914
         FormatStyle(4)  =   "frmEMSSB03p.frx":09C8
         FormatStyle(5)  =   "frmEMSSB03p.frx":0AA0
         FormatStyle(6)  =   "frmEMSSB03p.frx":0B58
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB03p.frx":0C38
      End
      Begin VB.Label lblUseF20 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารในการจัดทำใบขอซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6075
         TabIndex        =   17
         Top             =   735
         Width           =   1950
      End
      Begin VB.Label lblReqF20 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารรอการจัดทำใบขอซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   975
         TabIndex        =   16
         Top             =   735
         Width           =   1920
      End
      Begin VB.Label lblSearchF20 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ค้นหาเลขที่ใบเบิก พ.20"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   645
         TabIndex        =   15
         Top             =   300
         Width           =   1635
      End
   End
   Begin VB.CommandButton btnExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7785
      TabIndex        =   8
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton btnSelect 
      Caption         =   "ยืนยัน"
      Enabled         =   0   'False
      Height          =   375
      Left            =   90
      TabIndex        =   7
      Top             =   5445
      Width           =   1230
   End
   Begin VB.PictureBox picstatus 
      Appearance      =   0  'Flat
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12015
      TabIndex        =   9
      Top             =   8190
      Width           =   12015
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   13
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtDateTime 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   12
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaScreenNo 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   11
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaVersion 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   10
         Top             =   0
         Width           =   1000
      End
   End
End
Attribute VB_Name = "frmEMSSB03p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSSB03p"
Private Const FORM_TITLE = "ใบเบิก พ.20"
Private Const SCREEN_ID = "EMSSB03p"

Private mLock As clsLockUI
Private mConfirm As Boolean

Private mCArrayL As CgrdArray
Private mCArrayR As CgrdArray
Private mCGridExL As CGridEX
Private mCGridExR As CGridEX

Private setCArrayL As Boolean
Private setCArrayR As Boolean
Private cArrayL As CgrdArray
Private cArrayR As CgrdArray

Private Enum FORM_GRD
   COL_F020_ID = 0
   COL_F020_NO
   COL_F020_DATE
   COUNT_F020_COL
End Enum

Public Property Let SET_LEFT(ByVal val As Boolean)
   setCArrayL = val
End Property

Public Property Let SET_RIGHT(ByVal val As Boolean)
   setCArrayR = val
End Property

Public Property Get GET_CARRAYF020_LEFT() As CgrdArray
   Set GET_CARRAYF020_LEFT = mCArrayL
End Property

Public Property Get GET_CARRAYF020_RIGHT() As CgrdArray
   Set GET_CARRAYF020_RIGHT = mCArrayR
End Property

Public Property Let SET_CARRAYF020_LEFT(pArray As CgrdArray)
   Set cArrayL = pArray
End Property

Public Property Let SET_CARRAYF020_RIGHT(pArray As CgrdArray)
   Set cArrayR = pArray
End Property

Public Property Get GET_COMFIRM() As Boolean
   GET_COMFIRM = mConfirm
End Property

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = FORM_TITLE & " [" & Format_ScreenNo(SCREEN_ID, gCurrAppPartType) & "]"
   
   Call CenterForm(Me)
   Call InitForm_Style(Me, True, True)
   Set mCArrayL = New CgrdArray
   Set mCArrayR = New CgrdArray
   Set mCGridExL = New CGridEX
   Set mCGridExR = New CGridEX
   
   Call InitGrdL
   Call InitGrdR
   
   Call SetData
   Call HaveData
   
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

Private Sub InitGrdL()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdDataL, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสใบเบิก พ.20", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก พ.20", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเบิก", 2, jgexAlignCenter)
   m_TotalWidth = 7
   
   Call CrateGrid(grdDataL, m_GXColumns, m_TotalWidth)
   Call mCArrayL.init(FORM_GRD.COUNT_F020_COL)
   Call mCGridExL.InitObject(grdDataL, mCArrayL, , False)
  
   mCGridExL.AutoSortColumn = False
   mCGridExL.NotColumnResize = False
   mCGridExL.Rebind
   grdDataL.ColumnAutoResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdL")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrdR()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdDataR, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสใบเบิก พ.20", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก พ.20", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเบิก", 2, jgexAlignCenter)
   m_TotalWidth = 7

   Call CrateGrid(grdDataR, m_GXColumns, m_TotalWidth)
   Call mCArrayR.init(FORM_GRD.COUNT_F020_COL)
   Call mCGridExR.InitObject(grdDataR, mCArrayR, , False)
  
   mCGridExR.AutoSortColumn = False
   mCGridExR.NotColumnResize = False
   mCGridExR.Rebind
   grdDataR.ColumnAutoResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdR")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetData()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim colCount As Integer
   Dim tmpData As String
   Dim pDataL() As String
   Dim pDataR() As String
   
   If setCArrayL Then
      colCount = cArrayL.ColumnCount
      
      ReDim pDataL(colCount) As String
      mCArrayL.Clear
      
      For i = 1 To cArrayL.ItemCount
         tmpData = cArrayL.data(i, FORM_GRD.COL_F020_DATE)
         pDataL(FORM_GRD.COL_F020_ID) = cArrayL.data(i, FORM_GRD.COL_F020_ID)
         pDataL(FORM_GRD.COL_F020_NO) = cArrayL.data(i, FORM_GRD.COL_F020_NO)
         If tmpData <> "" Then
            pDataL(FORM_GRD.COL_F020_DATE) = ThaiDate(tmpData)
         End If
         If Not mCArrayL.Add(pDataL) Then Exit For
      Next
      mCGridExL.Rebind
   End If
   
   If setCArrayR Then
      colCount = cArrayR.ColumnCount
      
      ReDim pDataR(colCount) As String
      mCArrayR.Clear
      
      For i = 1 To cArrayR.ItemCount
         tmpData = cArrayR.data(i, FORM_GRD.COL_F020_DATE)
         pDataR(FORM_GRD.COL_F020_ID) = cArrayR.data(i, FORM_GRD.COL_F020_ID)
         pDataR(FORM_GRD.COL_F020_NO) = cArrayR.data(i, FORM_GRD.COL_F020_NO)
         If tmpData <> "" Then
            pDataR(FORM_GRD.COL_F020_DATE) = ThaiDate(tmpData)
         End If
         If Not mCArrayR.Add(pDataR) Then Exit For
      Next
      mCGridExR.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HaveData")
   Err.Raise gErrhandler.LastErrNo, "HaveData", gErrhandler.LastErrMsg
End Sub

Private Sub MoveForward(Optional ByVal rowIndex As Integer = 1)
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim pdata(FORM_GRD.COUNT_F020_COL) As String
   
   pdata(FORM_GRD.COL_F020_ID) = mCArrayL.data(rowIndex, FORM_GRD.COL_F020_ID)
   pdata(FORM_GRD.COL_F020_NO) = mCArrayL.data(rowIndex, FORM_GRD.COL_F020_NO)
   pdata(FORM_GRD.COL_F020_DATE) = mCArrayL.data(rowIndex, FORM_GRD.COL_F020_DATE)
   
   If Not mCArrayR.Add(pdata) Then GoTo BEFORE_EXIT
   
   If Not mCArrayL.Remove(rowIndex) Then GoTo BEFORE_EXIT
   
   mCGridExL.Rebind
   mCGridExR.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MoveForward")
   Err.Raise gErrhandler.LastErrNo, "MoveForward", gErrhandler.LastErrMsg
End Sub

Private Sub MoveBackward(Optional ByVal rowIndex As Integer = 1)
On Error GoTo ErrHandle

   Dim i As Integer
   Dim pdata(FORM_GRD.COUNT_F020_COL) As String
   
   pdata(FORM_GRD.COL_F020_ID) = mCArrayR.data(rowIndex, FORM_GRD.COL_F020_ID)
   pdata(FORM_GRD.COL_F020_NO) = mCArrayR.data(rowIndex, FORM_GRD.COL_F020_NO)
   pdata(FORM_GRD.COL_F020_DATE) = mCArrayR.data(rowIndex, FORM_GRD.COL_F020_DATE)
   
   If Not mCArrayL.Add(pdata) Then GoTo BEFORE_EXIT
   
   If Not mCArrayR.Remove(rowIndex) Then GoTo BEFORE_EXIT
   
   mCGridExL.Rebind
   mCGridExR.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MoveBackward")
   Err.Raise gErrhandler.LastErrNo, "MoveBackward", gErrhandler.LastErrMsg
End Sub

Private Sub HaveData()
On Error GoTo ErrHandle

   Dim blnHaveDataL As Boolean
   Dim blnHaveDataR As Boolean
   
   If mCArrayL.ItemCount > 0 Then blnHaveDataL = True
   If mCArrayR.ItemCount > 0 Then blnHaveDataR = True
   
   btnFwd.Enabled = blnHaveDataL
   btnFwdAll.Enabled = blnHaveDataL
   
   btnBwd.Enabled = blnHaveDataR
   btnBwdAll.Enabled = blnHaveDataR
   
   btnSelect.Enabled = blnHaveDataR

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HaveData")
   Err.Raise gErrhandler.LastErrNo, "HaveData", gErrhandler.LastErrMsg
End Sub

Private Sub btnExit_Click()
On Error GoTo ErrHandle
   
   Call Unload(Me)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "btnExit_Click")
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
   
   mConfirm = True
   Me.Hide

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

Private Sub btnFwd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdDataL.row = 0 Then GoTo BEFORE_EXIT
   Call MoveForward(grdDataL.row)
   Call HaveData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnFwd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnFwdAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArrayL.ItemCount = 0 Then GoTo BEFORE_EXIT
   Dim i As Integer
   For i = 1 To mCArrayL.ItemCount
      Call MoveForward
   Next
   Call HaveData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnFwdAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnBwd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdDataR.row = 0 Then GoTo BEFORE_EXIT
   Call MoveBackward(grdDataR.row)
   Call HaveData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnBwd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnBwdAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArrayR.ItemCount = 0 Then GoTo BEFORE_EXIT
   Dim i As Integer
   For i = 1 To mCArrayR.ItemCount
      Call MoveBackward
   Next
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnBwdAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdDataL_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArrayL.ItemCount = 0 Then GoTo BEFORE_EXIT
   If grdDataL.row = 0 Then GoTo BEFORE_EXIT
   'Call MoveForward(grdDataL.row)
   'Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnBwdAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdDataR_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArrayR.ItemCount = 0 Then GoTo BEFORE_EXIT
   If grdDataR.row = 0 Then GoTo BEFORE_EXIT
   'Call MoveBackward(grdDataR.row)
   'Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnBwdAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSearch_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtSearch)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSearch_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtSearch_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtSearch_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If mCArrayL.ItemCount = 0 Then KeyCode = 0: GoTo BEFORE_EXIT
      SendKeys "{TAB}"
      KeyCode = 0
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSearch_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSearch_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArrayL.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Dim dataSearch As String
   If KeyCode <> 13 Then
      dataSearch = Trim$(txtSearch.Text)
      grdDataL.row = mCArrayL.FindPattern(FORM_GRD.COL_F020_NO, dataSearch)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSearch_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mLock = Nothing
   Set mCArrayL = Nothing
   Set mCArrayR = Nothing
   Set mCGridExL = Nothing
   Set mCGridExR = Nothing
   Set cArrayL = Nothing
   Set cArrayR = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
