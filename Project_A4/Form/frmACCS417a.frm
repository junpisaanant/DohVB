VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS417a 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "แจ้งเตือนหมายเลขเครื่องจักรกล ที่ชำระเงินขายทอดตลาดครบแล้ว แต่ยังไม่ยืนยันรับของ [ACCS417a]"
   ClientHeight    =   5220
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8985
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5220
   ScaleWidth      =   8985
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7665
      TabIndex        =   1
      Top             =   4815
      Width           =   1230
   End
   Begin VB.CommandButton cmdSum 
      Caption         =   "สรุปบัญชีค่าเสื่อม"
      Height          =   375
      Left            =   60
      TabIndex        =   0
      Top             =   4815
      Width           =   1410
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4740
      Left            =   60
      TabIndex        =   2
      Top             =   30
      Width           =   8835
      _ExtentX        =   15584
      _ExtentY        =   8361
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
      FormatStyle(1)  =   "frmACCS417a.frx":0000
      FormatStyle(2)  =   "frmACCS417a.frx":015C
      FormatStyle(3)  =   "frmACCS417a.frx":020C
      FormatStyle(4)  =   "frmACCS417a.frx":02C0
      FormatStyle(5)  =   "frmACCS417a.frx":0398
      FormatStyle(6)  =   "frmACCS417a.frx":0450
      FormatStyle(7)  =   "frmACCS417a.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS417a.frx":0550
   End
End
Attribute VB_Name = "frmACCS417a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS417a"
Private Const SCREEN_ID = "ACCS417a"
Private Const TITLE_NAME = "แจ้งเตือนหมายเลขเครื่องจักรกล ที่ชำระเงินขายทอดตลาดครบแล้ว แต่ยังไม่ยืนยันรับของ"

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mConfirm As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_CONFIRM() As Boolean
   P_CONFIRM = mConfirm
End Property

Public Property Let P_ALERT_ARRAY_DATA(pData As CgrdArray)
   Call CloneCGridArray(pData, mCArray)
End Property

Private Sub cmdEnd_Click()
   On Error GoTo ErrHandle

   mConfirm = False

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
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
   On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then Exit Sub

   Call InitForm_Style(Me, blnSetGrid:=True)
   Call InitialGrid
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

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSum_Click()
   On Error GoTo ErrHandle

   Call ConfirmClick

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSum_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle

   mConfirm = False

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
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
   On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-26", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-26", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "P126_ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCGridEX.InitObject(grdData, mCArray, , True)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
   On Error GoTo ErrHandle

   Dim obj As control
   Dim i As Integer

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.alignMent = vbLeftJustify
         obj.inputStyle = eNormal
         obj.maxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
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

   Dim Index As Integer

   Index = 0
   grdData.tabIndex = Index
   Index = Index + 1
   cmdSum.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
   On Error GoTo ErrHandle

   Screen.MousePointer = vbDefault

   mConfirm = False
   If mCArray.ItemCount > 0 Then
      cmdSum.Enabled = True
   End If

   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
   On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
   mCGridEX.Rebind

   cmdSum.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ConfirmClick()
   On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mConfirm = True

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooesClick")
   Err.Raise gErrhandler.LastErrNo, "ChooesClick", gErrhandler.LastErrMsg
End Sub

