VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmLookup 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "รายชื่อระบบงาน "
   ClientHeight    =   5055
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5055
   ClipControls    =   0   'False
   Icon            =   "frmLookup.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5055
   ScaleWidth      =   5055
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   1
      Left            =   2490
      MaskColor       =   &H80000012&
      TabIndex        =   2
      Top             =   4545
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Height          =   360
      Index           =   0
      Left            =   1125
      MaskColor       =   &H80000012&
      TabIndex        =   1
      Top             =   4545
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4290
      Left            =   135
      TabIndex        =   0
      Top             =   135
      Width           =   4755
      _ExtentX        =   8387
      _ExtentY        =   7567
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      AllowColumnDrag =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmLookup.frx":000C
      Column(2)       =   "frmLookup.frx":00D4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmLookup.frx":0178
      FormatStyle(2)  =   "frmLookup.frx":0234
      FormatStyle(3)  =   "frmLookup.frx":0390
      FormatStyle(4)  =   "frmLookup.frx":0440
      FormatStyle(5)  =   "frmLookup.frx":04F4
      FormatStyle(6)  =   "frmLookup.frx":05CC
      ImageCount      =   0
      PrinterProperties=   "frmLookup.frx":0684
   End
End
Attribute VB_Name = "frmLookup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmLookup"
Private m_OldMP As Long

Private m_GrdArr As CgrdArray
Private WithEvents m_GrdEx As CGridEX
Attribute m_GrdEx.VB_VarHelpID = -1

Private m_sFormCaption As String
Private m_sHeader() As String

Public RetVal As eRetValue
Public RetRow As Long

Public Sub Init(ByVal pCaption As String, lk As CLookup, ByVal HeaderList As String, ByVal ColList As String)
On Error GoTo ErrHandle
   Dim i As Long, j As Long, n
   Dim arr() As String
   Dim ColName() As String
   m_sFormCaption = pCaption
   m_sHeader = Split(HeaderList, "|")
   ColName = Split(ColList, "|")
   Set m_GrdArr = New CgrdArray
   n = UBound(ColName) + 1
   m_GrdArr.Init n
   ReDim arr(0 To n - 1)
   
   For i = 0 To lk.count - 1
      For j = 0 To n - 1
         arr(j) = lk.ValueEx(i, ColName(j))
      Next j
      m_GrdArr.Add arr
   Next i
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init")
   Err.Raise gErrhandler.LastErrNo, "Init", gErrhandler.LastErrMsg
End Sub

Private Sub Init_Grid()
On Error GoTo ErrHandle
   Dim col As JSColumn
   Dim i As Long
   
   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = False
   
   GridEX1.Columns.Clear
   For i = 0 To UBound(m_sHeader)
      Set col = GridEX1.Columns.Add(m_sHeader(i), jgexText, jgexEditTextBox)
      col.Width = IIf(i = 0, 200, 400)
      col.HeaderAlignment = jgexAlignCenter
      col.TextAlignment = IIf(i = 0, jgexAlignCenter, jgexAlignLeft)
   Next i
   
   Set m_GrdEx = New CGridEX
   Call m_GrdEx.InitObject(GridEX1, m_GrdArr, , False)
   Theme_SetGrid m_GrdEx
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Grid")
   Err.Raise gErrhandler.LastErrNo, "Init_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   Select Case Index
      Case 0 'OK
         RetVal = ev_RET_OK
         RetRow = GridEX1.RowIndex(GridEX1.Row)
      Case 1 'Cancel
         RetVal = ev_RET_CANCEL
   End Select
   Screen.MousePointer = m_OldMP
   Me.Hide
   DoEvents
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdAct_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
Static f As Integer
Dim i As Integer

   If f = 0 Then
      f = 1
      Call Init_Grid
      m_GrdEx.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Me.Caption = m_sFormCaption
   m_OldMP = Screen.MousePointer
   SYS_RemoveMenus Me.hwnd, False, False, True, True, True, True, True
   Screen.MousePointer = vbDefault
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo ErrHandle
   If UnloadMode = vbFormControlMenu Then
      Screen.MousePointer = m_OldMP
      RetVal = ev_RET_CANCEL
      Cancel = True
      Me.Hide
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_QueryUnload")
   Err.Raise gErrhandler.LastErrNo, "Form_QueryUnload", gErrhandler.LastErrMsg
End Sub




Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Screen.MousePointer = m_OldMP
   Set m_GrdArr = Nothing
   Set m_GrdEx = Nothing
   Set frmLookup = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub



Private Sub m_grdex_RowDbClick(ByVal RowIndex As Long)
On Error GoTo ErrHandle
   RetVal = ev_RET_OK
   RetRow = RowIndex
   m_OldMP = Screen.MousePointer
   Me.Hide
   DoEvents
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "m_grdex_RowDbClick")
   Err.Raise gErrhandler.LastErrNo, "m_grdex_RowDbClick", gErrhandler.LastErrMsg
End Sub
