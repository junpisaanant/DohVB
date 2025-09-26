VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmOrderOrg 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เลือกหน่วยงาน"
   ClientHeight    =   4995
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7140
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4995
   ScaleWidth      =   7140
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdOrder 
      Caption         =   "เลื่อนไปล่างสุด"
      Height          =   360
      Index           =   3
      Left            =   5790
      TabIndex        =   4
      Top             =   1395
      Width           =   1185
   End
   Begin VB.CommandButton cmdOrder 
      Caption         =   "เลื่อนลง"
      Height          =   360
      Index           =   2
      Left            =   5790
      TabIndex        =   3
      Top             =   990
      Width           =   1185
   End
   Begin VB.CommandButton cmdOrder 
      Caption         =   "เลื่อนขึ้น"
      Height          =   360
      Index           =   1
      Left            =   5790
      TabIndex        =   2
      Top             =   585
      Width           =   1185
   End
   Begin VB.CommandButton cmdOrder 
      Caption         =   "เลื่อนไปบนสุด"
      Height          =   360
      Index           =   0
      Left            =   5790
      TabIndex        =   1
      Top             =   180
      Width           =   1185
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   1
      Left            =   5790
      MaskColor       =   &H80000012&
      TabIndex        =   6
      Top             =   4395
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Height          =   360
      Index           =   0
      Left            =   5790
      MaskColor       =   &H80000012&
      TabIndex        =   5
      Top             =   3960
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin GridEX20.GridEX GridEX2 
      Height          =   4590
      Left            =   225
      TabIndex        =   0
      Top             =   180
      Width           =   5415
      _ExtentX        =   9551
      _ExtentY        =   8096
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmOrderOrg.frx":0000
      Column(2)       =   "frmOrderOrg.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmOrderOrg.frx":016C
      FormatStyle(2)  =   "frmOrderOrg.frx":0228
      FormatStyle(3)  =   "frmOrderOrg.frx":0384
      FormatStyle(4)  =   "frmOrderOrg.frx":0434
      FormatStyle(5)  =   "frmOrderOrg.frx":04E8
      FormatStyle(6)  =   "frmOrderOrg.frx":05C0
      ImageCount      =   0
      PrinterProperties=   "frmOrderOrg.frx":0678
   End
End
Attribute VB_Name = "frmOrderOrg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Const MODULE_NAME = "frmOrderOrg"

Private m_arr As CgrdArray
Private WithEvents m_grdex As CGridEX
Attribute m_grdex.VB_VarHelpID = -1
Private mLock As clsLockUI
Private m_lLastMP As Long
Public OrgIDParent As String
Public RetVal As eRetValue






Public Property Get OrgCount() As Long
On Error GoTo ErrHandle
   OrgCount = m_arr.ItemCount
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_OrgCount")
   Err.Raise gErrhandler.LastErrNo, "PropGet_OrgCount", gErrhandler.LastErrMsg
End Property


Public Property Get OrgID(ByVal Index As Long) As String
On Error GoTo ErrHandle
   OrgID = m_arr(Index + 1, 2)
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_OrgID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_OrgID", gErrhandler.LastErrMsg
End Property



Private Function SearchOrg(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim i As Long, n As Long
Dim arr(0 To 2) As String
Dim sCode As String, sName As String

   SearchOrg = False
   'Prepair input
   If Not SASC_AddValue("USER_ID", CStr(g_UserInfo.UserID), ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("ORG_ID_PARENT", OrgIDParent, ErrMsg) Then Exit Function
      
   'Call service
   If Not SASC_CallService("ORG_LstOrg", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   m_arr.Clear
   For i = 0 To n - 1
      arr(0) = g_SASC.GetValue("ORG_CODE", i) & "-" & g_SASC.GetValue("ORG_SUBCODE", i)
      arr(1) = g_SASC.GetValue("ORG_NAME", i)
      arr(2) = g_SASC.GetValue("ORG_ID", i)
      Call m_arr.Add(arr)
   Next i
      
   m_grdex.Rebind
   
   SearchOrg = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchOrg")
   Err.Raise gErrhandler.LastErrNo, "SearchOrg", gErrhandler.LastErrMsg
End Function


Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0 'OK
         If GridEX2.Row <= 0 Then
            Call ShowMsg(MSG_ORG_ERR_0039, vbInformation)
            mLock.UnlockUI
            Exit Sub
         End If
         RetVal = ev_RET_OK
         
      Case 1 'Cancel
         RetVal = ev_RET_CANCEL
   End Select
   Me.Hide
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrder_Click(Index As Integer)
On Error GoTo ErrHandle
Dim idx As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If GridEX2.Row <= 0 Then GoTo BEFORE_EXIT
   idx = GridEX2.RowIndex(GridEX2.Row)
   Select Case Index
      Case 0 'Move First
         If idx > 1 Then
            m_arr.MoveRow 1, idx
            GridEX2.Refetch True
            GridEX2.RowSelected(1) = True
         End If
         
      Case 1 'Move Pre
         If idx > 1 Then
            m_arr.MoveRow idx - 1, idx
            GridEX2.RefreshRowIndex idx - 1
            GridEX2.RefreshRowIndex idx
            GridEX2.RowSelected(GridEX2.Row - 1) = True
         End If
      Case 2 'Move Next
         If idx < m_arr.ItemCount Then
            m_arr.MoveRow idx + 1, idx
            GridEX2.RefreshRowIndex idx
            GridEX2.RefreshRowIndex idx + 1
            GridEX2.RowSelected(GridEX2.Row + 1) = True
         End If
         
      Case 3 'Move Last
         If idx < m_arr.ItemCount Then
            m_arr.MoveRow m_arr.ItemCount, idx
            GridEX2.Refetch True
            GridEX2.RowSelected(m_arr.ItemCount) = True
         End If
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrder_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
Static f As Integer
Dim s As String
   If f = 0 Then
      f = 1
      m_lLastMP = Screen.MousePointer
      Set mLock = New clsLockUI
      Call mLock.Init(Me)
      Call Theme_SetForm(Me)
      Call init_grid
      If Not SearchOrg(s) Then
         ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
      End If
      Screen.MousePointer = vbDefault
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


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo ErrHandle
   If UnloadMode = vbFormControlMenu Then
      RetVal = ev_RET_CANCEL
      Cancel = True
      Me.Hide
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_QueryUnload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Screen.MousePointer = m_lLastMP
   Set m_arr = Nothing
   Set m_grdex = Nothing
   Set frmOrderOrg = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub init_grid()
On Error GoTo ErrHandle
Dim col As JSColumn
        
   
   GridEX2.AllowAddNew = False
   GridEX2.AllowDelete = False
   GridEX2.AllowEdit = False
      
   GridEX2.Columns.Clear
   Set col = GridEX2.Columns.Add("รหัสหน่วยงาน", jgexText, jgexEditNone)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   
   Set col = GridEX2.Columns.Add("ชื่อหน่วยงาน", jgexText, jgexEditNone)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
      
   Set m_arr = New CgrdArray
   m_arr.Init (3)
   Set m_grdex = New CGridEX
   Call m_grdex.InitObject(GridEX2, m_arr, , True)
   m_grdex.Rebind
   Call Theme_SetGrid(m_grdex)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "init_grid")
   Err.Raise gErrhandler.LastErrNo, "init_grid", gErrhandler.LastErrMsg
End Sub


