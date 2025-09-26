VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS184 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   4365
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7260
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4365
   ScaleWidth      =   7260
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   315
      Left            =   5940
      TabIndex        =   3
      Top             =   4020
      Width           =   1275
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   315
      Left            =   60
      TabIndex        =   2
      Top             =   4020
      Width           =   1185
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   3945
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   7215
      Begin GridEX20.GridEX grdData 
         Height          =   3660
         Left            =   60
         TabIndex        =   1
         Top             =   150
         Width           =   7065
         _ExtentX        =   12462
         _ExtentY        =   6456
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         RowHeight       =   19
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS184.frx":0000
         FormatStyle(2)  =   "frmACCS184.frx":015C
         FormatStyle(3)  =   "frmACCS184.frx":020C
         FormatStyle(4)  =   "frmACCS184.frx":02C0
         FormatStyle(5)  =   "frmACCS184.frx":0398
         FormatStyle(6)  =   "frmACCS184.frx":0450
         FormatStyle(7)  =   "frmACCS184.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS184.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS184"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmACCS184"
Private Const TITLE_NAME As String = "ข้อมูลประเภทค่าใช้จ่าย"
Private Const SCREEN_ID As String = "ACCS184"

Private iMode As Enum_ScrMode

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mLock As clsLockUI

Private Enum GCOL
   C_EXP_CODE = 0
   C_EXP_NAME
   C_EXP_BUDGET_TYPE
   C_EXP_AMOUNT
   C_EXP_ID
   C_EXP_D_ID
   C_COUNT
End Enum

Private mSelectedRow As Long
Private mSelected As Boolean

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_SELECTED_ROW() As Long
   P_SELECTED_ROW = mSelectedRow
End Property

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทค่าใช้จ่าย", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทค่าใช้จ่าย", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงบประมาณ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
      
   m_TotalWidth = 15
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdSelect, i)
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Public Function Init(lngSout As Long) As Boolean
On Error GoTo ErrHandle
Dim cls As clsPipeData
Set cls = New clsPipeData

Dim i As Integer
Dim rowCount As Long
Dim pData() As String

Init = False

   rowCount = SASDGetValue(gSaSc, lngSout, ROW_COUNT)

   ReDim pData(GCOL.C_COUNT) As String

   With cls
   
      Call .Init(gSaSc, ColumnPipe, rowCount, GCOL.C_COUNT, lngSout)
      
      Call .SetValue(GCOL.C_EXP_ID, "EXP_ID")
       Call .SetValue(GCOL.C_EXP_D_ID, "EXP_D_ID")
      Call .SetValue(GCOL.C_EXP_CODE, "EXP_CODE")
      Call .SetValue(GCOL.C_EXP_NAME, "EXP_NAME")
      Call .SetValue(GCOL.C_EXP_BUDGET_TYPE, "BUDGET_TYPE")
      Call .SetValue(GCOL.C_EXP_AMOUNT, "AVAILABLE_BALANCE")
      
      For i = 0 To rowCount - 1
         
         pData(GCOL.C_EXP_ID) = .GetValue(GCOL.C_EXP_ID)
         pData(GCOL.C_EXP_D_ID) = .GetValue(GCOL.C_EXP_D_ID)
         
         pData(GCOL.C_EXP_CODE) = .GetValue(GCOL.C_EXP_CODE)
         pData(GCOL.C_EXP_NAME) = .GetValue(GCOL.C_EXP_NAME)
         pData(GCOL.C_EXP_AMOUNT) = Format_Number(.GetValue(GCOL.C_EXP_AMOUNT))
         
         pData(GCOL.C_EXP_BUDGET_TYPE) = .GetValue(GCOL.C_EXP_BUDGET_TYPE)
         
         Select Case pData(GCOL.C_EXP_BUDGET_TYPE)
            Case CONST_BUDGET_TYPE_I
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_I
            Case CONST_BUDGET_TYPE_O
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_O
            Case CONST_BUDGET_TYPE_P
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_P
            Case CONST_BUDGET_TYPE_H
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_H
            Case CONST_BUDGET_TYPE_E
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_E
         End Select

         mCArray.Add pData
         
      Next i
   
   End With
   
   mCGridEX.Rebind

   SetLocalMode Ready

Init = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init")
   Err.Raise gErrhandler.LastErrNo, "Init", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdSelect.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdSelect.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle

   mSelectedRow = grdData.row
   mSelected = True
   DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Call SelectData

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
   mLock.Init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCArray = New CgrdArray
   Set mCGridEX = New CGridEX
   
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   Call InitCtrlProperty
   
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   CenterForm Me
   
   SetLocalMode Initial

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

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS184 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call SelectData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
