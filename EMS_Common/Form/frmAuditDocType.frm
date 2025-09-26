VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmAuditDocType 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลประเภทเอกสาร [AUDIT_DOC_TYPE]"
   ClientHeight    =   5250
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6690
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5250
   ScaleWidth      =   6690
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   315
      Left            =   75
      TabIndex        =   1
      Top             =   4890
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   315
      Left            =   5310
      TabIndex        =   0
      Top             =   4890
      Width           =   1300
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4755
      Left            =   75
      TabIndex        =   2
      Top             =   60
      Width           =   6540
      _ExtentX        =   11536
      _ExtentY        =   8387
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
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
      FormatStyle(1)  =   "frmAuditDocType.frx":0000
      FormatStyle(2)  =   "frmAuditDocType.frx":015C
      FormatStyle(3)  =   "frmAuditDocType.frx":020C
      FormatStyle(4)  =   "frmAuditDocType.frx":02C0
      FormatStyle(5)  =   "frmAuditDocType.frx":0398
      FormatStyle(6)  =   "frmAuditDocType.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmAuditDocType.frx":0530
   End
End
Attribute VB_Name = "frmAuditDocType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmAuditDocType"
Private Const SCREEN_ID = "AUDIT_DOC_TYPE"
Private Const TITLE_NAME = "ข้อมูลประเภทเอกสาร"

Private Enum GCOL
   C_DOC_TYPE_CODE
   C_DOC_TYPE_NAME
   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mSelected As Boolean
Private mDocTypeCode As String
Private mDocTypeName As String


'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_DOC_TYPE_CODE() As String
   P_DOC_TYPE_CODE = mDocTypeCode
End Property

Public Property Get P_DOC_TYPE_NAME() As String
   P_DOC_TYPE_NAME = mDocTypeName
End Property


'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
    
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub


'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   
   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   mSelected = False
   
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


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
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

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทเอกสาร", 30, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทเอกสาร", 70, jgexAlignLeft)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , True)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.alignment = vbLeftJustify
         obj.InputStyle = eNormal
         obj.MaxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
         obj.BackColor = &HFFFFFF
         obj.DisableBackColor = &HE0E0E0
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is OptionButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CheckBox Then
         obj.TabStop = True
      End If
   Next
   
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
   grdData.TabIndex = index
   index = index + 1
   cmdChoose.TabIndex = index
   index = index + 1
   cmdExit.TabIndex = index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Screen.MousePointer = vbDefault
   
   mSelected = False
   cmdChoose.Enabled = False
   
   If Not ListAuditDocType Then
      GoTo BEFORE_EXIT
   End If
   
   cmdChoose.Enabled = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   mDocTypeCode = mCArray(grdData.row, GCOL.C_DOC_TYPE_CODE)
   mDocTypeName = mCArray(grdData.row, GCOL.C_DOC_TYPE_NAME)
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Function ListAuditDocType() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strAuditSystem As String
   
   ListAuditDocType = False
   
   strServiceName = "Acc_LstAuditDocType"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strAuditSystem = APP_CODE
   
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_SYSTEM", strAuditSystem) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   If lngRowCount <> 0 Then
      ReDim strData(GCOL.C_COUNT) As String
      Set cls = New clsPipeData
      
      With cls
         If Not .Init(gSaSc, columnpipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
            GoTo BEFORE_EXIT
         End If
               
         Call .SetValue(GCOL.C_DOC_TYPE_CODE, "DOC_TYPE_CODE")
         Call .SetValue(GCOL.C_DOC_TYPE_NAME, "DOC_TYPE_NAME")
         
         For i = 1 To lngRowCount
            strData(GCOL.C_DOC_TYPE_CODE) = .GetValue(GCOL.C_DOC_TYPE_CODE)
            strData(GCOL.C_DOC_TYPE_NAME) = .GetValue(GCOL.C_DOC_TYPE_NAME)
            
            If Not mCArray.Add(strData) Then
               GoTo BEFORE_EXIT
            End If
         Next i
      End With
      
      mCGridEX.Rebind
   
   End If
   
   ListAuditDocType = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListAuditDocType")
   Err.Raise gErrhandler.LastErrNo, "ListAuditDocType", gErrhandler.LastErrMsg
End Function
