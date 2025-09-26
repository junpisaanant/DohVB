VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA44 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ใบเบิกภายในหน่วยงาน"
   ClientHeight    =   5835
   ClientLeft      =   105
   ClientTop       =   1905
   ClientWidth     =   9105
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5835
   ScaleWidth      =   9105
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7730
      TabIndex        =   6
      Top             =   5415
      Width           =   1300
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   75
      TabIndex        =   5
      Top             =   5415
      Width           =   1300
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   5295
      Left            =   75
      TabIndex        =   7
      Top             =   60
      Width           =   8955
      Begin VB.CommandButton cmdRemoveAll 
         Caption         =   "<<"
         Height          =   375
         Left            =   4095
         TabIndex        =   12
         Top             =   3525
         Width           =   720
      End
      Begin VB.CommandButton cmdAddAll 
         Caption         =   ">>"
         Height          =   375
         Left            =   4095
         TabIndex        =   11
         Top             =   2040
         Width           =   720
      End
      Begin EMS.SmartTextBox txtF102No 
         Height          =   315
         Left            =   2355
         TabIndex        =   0
         Top             =   270
         Width           =   2505
         _ExtentX        =   4419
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
      Begin VB.CommandButton cmdAdd 
         Caption         =   ">"
         Height          =   375
         Left            =   4095
         TabIndex        =   2
         Top             =   2460
         Width           =   720
      End
      Begin VB.CommandButton cmdRemove 
         Caption         =   "<"
         Height          =   375
         Left            =   4095
         TabIndex        =   3
         Top             =   3120
         Width           =   720
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4125
         Left            =   75
         TabIndex        =   1
         Top             =   1035
         Width           =   4000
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
         FormatStyle(1)  =   "frmEMSSA44.frx":0000
         FormatStyle(2)  =   "frmEMSSA44.frx":015C
         FormatStyle(3)  =   "frmEMSSA44.frx":020C
         FormatStyle(4)  =   "frmEMSSA44.frx":02C0
         FormatStyle(5)  =   "frmEMSSA44.frx":0398
         FormatStyle(6)  =   "frmEMSSA44.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSSA44.frx":0530
      End
      Begin GridEX20.GridEX grdDataForBuy 
         Height          =   4125
         Left            =   4845
         TabIndex        =   4
         Top             =   1020
         Width           =   4000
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
         FormatStyle(1)  =   "frmEMSSA44.frx":0708
         FormatStyle(2)  =   "frmEMSSA44.frx":0864
         FormatStyle(3)  =   "frmEMSSA44.frx":0914
         FormatStyle(4)  =   "frmEMSSA44.frx":09C8
         FormatStyle(5)  =   "frmEMSSA44.frx":0AA0
         FormatStyle(6)  =   "frmEMSSA44.frx":0B58
         ImageCount      =   0
         PrinterProperties=   "frmEMSSA44.frx":0C38
      End
      Begin VB.Label lblListF102ForBuy 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารในการจัดทำใบขอซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6075
         TabIndex        =   10
         Top             =   735
         Width           =   1950
      End
      Begin VB.Label lblListF102 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารรอการจัดทำใบขอซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   975
         TabIndex        =   9
         Top             =   735
         Width           =   1920
      End
      Begin VB.Label lblF102No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ค้นหาเลขที่ใบเบิก - จ่ายพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   300
         TabIndex        =   8
         Top             =   270
         Width           =   1965
      End
   End
End
Attribute VB_Name = "frmEMSSA44"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA44"
Private Const SCREEN_ID = "EMSSA44"
Private Const TITLE_NAME = "ใบเบิกภายในหน่วยงาน"

Public Event CallService(ByRef isOK As Boolean, ByRef pCArray As CgrdArray)

Private Enum GCOL
   C_F102_NO
   C_F102_DATE
   C_STATUS
   C_F102_ID
   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mCArrayForBuy As CgrdArray
Private mCGridExForBuy As CGridEX
Private mCArrayTmp As CgrdArray

Private mSelected As Boolean
Private mSout As Long


'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Let P_SOUT(value As Long)
   mSout = value
End Property

Public Property Set P_CGRD_ARRAY(value As CgrdArray)
   Set mCArrayTmp = value
End Property


'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True)
   Call InitialGrid
   Call InitialGridForBuy
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mCArrayForBuy = Nothing
   Set mCGridExForBuy = Nothing
   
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


'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim blnOK As Boolean
   
   mSelected = True
   RaiseEvent CallService(blnOK, mCArrayForBuy)
   
   If blnOK Then
      Me.Hide
   End If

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   mSelected = False
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call AddSingle

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddAll_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call AddAll

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRemove_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call RemoveSingle

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRemove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRemoveAll_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call RemoveAll

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRemoveAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub txtF102No_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   grdData.row = mCArray.FindPattern(GCOL.C_F102_NO, txtF102No.Text)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF102No_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก", 40, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเบิก", 30, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 30, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F102_ID", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitialGridForBuy()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridExForBuy = New CGridEX
   Set mCArrayForBuy = New CgrdArray

   Call Grid_Init_Default(grdDataForBuy, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก", 40, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเบิก", 30, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 30, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F102_ID", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100

   Call CrateGrid(grdDataForBuy, m_GXColumns, m_TotalWidth)
   Call mCArrayForBuy.init(GCOL.C_COUNT)
   Call mCGridExForBuy.InitObject(grdDataForBuy, mCArrayForBuy, , False)

   mCGridExForBuy.AutoSortColumn = False
   mCGridExForBuy.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGridForBuy")
   Err.Raise gErrhandler.LastErrNo, "InitialGridForBuy", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Call ResetControlProperty(Me)
   
   txtF102No.MaxLength = 20
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim index As Integer
   
   index = 0
   txtF102No.tabIndex = index
   index = index + 1
   grdData.tabIndex = index
   index = index + 1
   cmdAddAll.tabIndex = index
   index = index + 1
   cmdAdd.tabIndex = index
   index = index + 1
   cmdRemove.tabIndex = index
   index = index + 1
   cmdRemoveAll.tabIndex = index
   index = index + 1
   grdDataForBuy.tabIndex = index
   index = index + 1
   cmdConfirm.tabIndex = index
   index = index + 1
   cmdExit.tabIndex = index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   mSelected = False
   
   If Not ListF102ForBuy Then
      GoTo BEFORE_EXIT
   End If
   
   Call CheckGridEmpty
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Function DecodeStatus(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case F102_STATUS_OPEN
         DecodeStatus = F102_STATUS_OPEN_DESC
      Case F102_STATUS_APPROVE
         DecodeStatus = F102_STATUS_APPROVE_DESC
      Case F102_STATUS_PROCUMENT
         DecodeStatus = F102_STATUS_PROCUMENT_DESC
      Case F102_STATUS_CLOSE
         DecodeStatus = F102_STATUS_CLOSE_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeStatus", gErrhandler.LastErrMsg
End Function

Private Function ListF102ForBuy() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   ListF102ForBuy = False
   
   mCArray.Clear
   mCGridEx.Rebind
   
   If mCArrayTmp.ItemCount <> 0 Then
      Call CloneMarray(mCArrayTmp, mCArrayForBuy)
      mCGridExForBuy.Rebind
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, mSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, mSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, mSout) Then
         GoTo BEFORE_EXIT
      End If
            
      Call .SetValue(GCOL.C_F102_ID, "F102_ID")
      Call .SetValue(GCOL.C_F102_NO, "F102_NO")
      Call .SetValue(GCOL.C_F102_DATE, "F102_DATE")
      Call .SetValue(GCOL.C_STATUS, "STATUS")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_F102_ID) = .GetValue(GCOL.C_F102_ID)
         strData(GCOL.C_F102_NO) = .GetValue(GCOL.C_F102_NO)
         strData(GCOL.C_F102_DATE) = ThaiDate(.GetValue(GCOL.C_F102_DATE))
         strData(GCOL.C_STATUS) = DecodeStatus(.GetValue(GCOL.C_STATUS))
         
         If mCArrayForBuy.FindItem(GCOL.C_F102_ID, strData(GCOL.C_F102_ID)) = 0 Then
            If Not mCArray.Add(strData) Then
               GoTo BEFORE_EXIT
            End If
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   ListF102ForBuy = True
   
BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListF102ForBuy")
   Err.Raise gErrhandler.LastErrNo, "ListF102ForBuy", gErrhandler.LastErrMsg
End Function

Private Sub AddSingle()
On Error GoTo ErrHandle
   
   Dim strData(GCOL.C_COUNT) As String
   
   strData(GCOL.C_F102_ID) = mCArray(grdData.row, GCOL.C_F102_ID)
   strData(GCOL.C_F102_NO) = mCArray(grdData.row, GCOL.C_F102_NO)
   strData(GCOL.C_F102_DATE) = mCArray(grdData.row, GCOL.C_F102_DATE)
   strData(GCOL.C_STATUS) = mCArray(grdData.row, GCOL.C_STATUS)
   
   If Not mCArrayForBuy.Add(strData) Then
      GoTo BEFORE_EXIT
   End If
   
   mCGridExForBuy.Rebind
   mCArray.Remove (grdData.row)
   mCGridEx.Rebind
   
   Call CheckGridEmpty
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddSingle")
   Err.Raise gErrhandler.LastErrNo, "AddSingle", gErrhandler.LastErrMsg
End Sub

Private Sub AddAll()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim strData(GCOL.C_COUNT) As String
   
   For i = 1 To mCArray.ItemCount
      strData(GCOL.C_F102_ID) = mCArray(i, GCOL.C_F102_ID)
      strData(GCOL.C_F102_NO) = mCArray(i, GCOL.C_F102_NO)
      strData(GCOL.C_F102_DATE) = mCArray(i, GCOL.C_F102_DATE)
      strData(GCOL.C_STATUS) = mCArray(i, GCOL.C_STATUS)
      
      If Not mCArrayForBuy.Add(strData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   mCGridExForBuy.Rebind
   mCArray.Clear
   mCGridEx.Rebind
   
   Call CheckGridEmpty
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddAll")
   Err.Raise gErrhandler.LastErrNo, "AddAll", gErrhandler.LastErrMsg
End Sub

Private Sub RemoveSingle()
On Error GoTo ErrHandle
   
   Dim strData(GCOL.C_COUNT) As String
   
   strData(GCOL.C_F102_ID) = mCArrayForBuy(grdDataForBuy.row, GCOL.C_F102_ID)
   strData(GCOL.C_F102_NO) = mCArrayForBuy(grdDataForBuy.row, GCOL.C_F102_NO)
   strData(GCOL.C_F102_DATE) = mCArrayForBuy(grdDataForBuy.row, GCOL.C_F102_DATE)
   strData(GCOL.C_STATUS) = mCArrayForBuy(grdDataForBuy.row, GCOL.C_STATUS)
   
   If Not mCArray.Add(strData) Then
      GoTo BEFORE_EXIT
   End If
   
   mCGridEx.Rebind
   mCArrayForBuy.Remove (grdDataForBuy.row)
   mCGridExForBuy.Rebind
   
   Call CheckGridEmpty
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RemoveSingle")
   Err.Raise gErrhandler.LastErrNo, "RemoveSingle", gErrhandler.LastErrMsg
End Sub

Private Sub RemoveAll()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim strData(GCOL.C_COUNT) As String
   
   For i = 1 To mCArrayForBuy.ItemCount
      strData(GCOL.C_F102_ID) = mCArrayForBuy(i, GCOL.C_F102_ID)
      strData(GCOL.C_F102_NO) = mCArrayForBuy(i, GCOL.C_F102_NO)
      strData(GCOL.C_F102_DATE) = mCArrayForBuy(i, GCOL.C_F102_DATE)
      strData(GCOL.C_STATUS) = mCArrayForBuy(i, GCOL.C_STATUS)
      
      If Not mCArray.Add(strData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   mCGridEx.Rebind
   mCArrayForBuy.Clear
   mCGridExForBuy.Rebind
   
   Call CheckGridEmpty
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RemoveAll")
   Err.Raise gErrhandler.LastErrNo, "RemoveAll", gErrhandler.LastErrMsg
End Sub

Private Sub CheckGridEmpty()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      cmdAdd.Enabled = False
      cmdAddAll.Enabled = False
   Else
      cmdAdd.Enabled = True
      cmdAddAll.Enabled = True
   End If
   
   If mCArrayForBuy.ItemCount = 0 Then
      cmdRemove.Enabled = False
      cmdRemoveAll.Enabled = False
      cmdConfirm.Enabled = False
   Else
      cmdRemove.Enabled = True
      cmdRemoveAll.Enabled = True
      cmdConfirm.Enabled = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckGridEmpty")
   Err.Raise gErrhandler.LastErrNo, "CheckGridEmpty", gErrhandler.LastErrMsg
End Sub
