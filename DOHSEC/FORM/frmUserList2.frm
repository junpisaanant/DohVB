VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmUserList2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "User List"
   ClientHeight    =   5175
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8790
   ClipControls    =   0   'False
   Icon            =   "frmUserList2.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5175
   ScaleWidth      =   8790
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "เลือกทั้งหมด"
      Height          =   360
      Index           =   0
      Left            =   270
      MaskColor       =   &H80000012&
      TabIndex        =   1
      Top             =   4620
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Height          =   360
      Index           =   1
      Left            =   3143
      MaskColor       =   &H80000012&
      TabIndex        =   2
      Top             =   4620
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   2
      Left            =   4478
      MaskColor       =   &H80000012&
      TabIndex        =   3
      Top             =   4620
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4290
      Left            =   270
      TabIndex        =   0
      Top             =   180
      Width           =   8250
      _ExtentX        =   14552
      _ExtentY        =   7567
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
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
      Column(1)       =   "frmUserList2.frx":000C
      Column(2)       =   "frmUserList2.frx":00D4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmUserList2.frx":0178
      FormatStyle(2)  =   "frmUserList2.frx":0234
      FormatStyle(3)  =   "frmUserList2.frx":0390
      FormatStyle(4)  =   "frmUserList2.frx":0440
      FormatStyle(5)  =   "frmUserList2.frx":04F4
      FormatStyle(6)  =   "frmUserList2.frx":05CC
      ImageCount      =   0
      PrinterProperties=   "frmUserList2.frx":0684
   End
End
Attribute VB_Name = "frmUserList2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmUserList2"
Private mLock As clsLockUI
Private m_GrdArr As CgrdArray
Private WithEvents m_GrdEx As CGridEX
Attribute m_GrdEx.VB_VarHelpID = -1
Private m_OldMP As Long

Private m_lRowIndex() As Long
Public RetVal  As eRetValue
Public SelectCount As Long
Public AppID As String
Public GroupID As String
Public GroupName As String

Private Const CN_SELECT_ROW = 0
Private Const CN_USER_NAME = 1
Private Const CN_FIRSTLAST_NAME = 2
Private Const CN_ORG_NAME = 3
Private Const CN_USER_ID = 4
Private Const CN_ORG_ID = 5
Private Const CN_COL_COUNT = 6
Private Sub Init_Grid()
On Error GoTo ErrHandle
Dim col As JSColumn
   
   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = True
   
   GridEX1.Columns.Clear
   
   Set col = GridEX1.Columns.Add("เลือก", jgexCheckBox, jgexEditCheckBox)
   col.Width = 200
   col.HeaderAlignment = jgexAlignCenter
   
   
   Set col = GridEX1.Columns.Add("ชื่อผู้ใช้", jgexText, jgexEditNone)
   col.Width = 600
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   
   Set col = GridEX1.Columns.Add("ชื่อ - สกุล", jgexText, jgexEditNone)
   col.Width = 1200
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   
   Set col = GridEX1.Columns.Add("ชื่อหน่วยงาน", jgexText, jgexEditNone)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
      
   Set m_GrdArr = New CgrdArray
   m_GrdArr.Init CN_COL_COUNT
   Set m_GrdEx = New CGridEX
   Call m_GrdEx.InitObject(GridEX1, m_GrdArr, , True)
   Call m_GrdEx.Prompt_Add(1, True)
   Theme_SetGrid m_GrdEx
   
   m_GrdEx.Rebind
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Grid")
   Err.Raise gErrhandler.LastErrNo, "Init_Grid", gErrhandler.LastErrMsg
End Sub


Private Function List_User(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   Dim arr(0 To CN_COL_COUNT - 1) As String
      
   List_User = False
   
   If Not SASC_AddValue("USER_ID", CStr(g_UserInfo.UserID), ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", AppID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("GROUP_ID", GroupID, ErrMsg) Then Exit Function
   
   'Call service
   If Not SASC_CallService("SEC_LstUserGroup", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   m_GrdArr.Clear
   For i = 0 To n - 1
      arr(CN_SELECT_ROW) = "0"
      arr(CN_USER_NAME) = g_SASC.GetValue("USER_NAME", i)
      arr(CN_FIRSTLAST_NAME) = g_SASC.GetValue("FIRSTNAME", i) & " " & g_SASC.GetValue("LASTNAME", i)
      arr(CN_ORG_ID) = g_SASC.GetValue("ORG_ID", i)
      arr(CN_ORG_NAME) = g_LkOrg.Value(arr(CN_ORG_ID), "ORG_NAME")
      arr(CN_USER_ID) = g_SASC.GetValue("USER_ID", i)
      
      Call m_GrdArr.Add(arr)
   Next i
   
   m_GrdEx.Rebind
   
   List_User = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "List_User")
   Err.Raise gErrhandler.LastErrNo, "List_User", gErrhandler.LastErrMsg
End Function





Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim i As Long
   mLock.LockUI
   Select Case Index
      Case 0 'Select All
         For i = 1 To m_GrdArr.ItemCount
            m_GrdArr(i, CN_SELECT_ROW) = "-1"
         Next i
         m_GrdEx.Rebind
      Case 1 'OK
         SelectCount = 0
         For i = 1 To m_GrdArr.ItemCount
            If val(m_GrdArr(i, CN_SELECT_ROW)) <> 0 Then
               If (val(AppID) = 1) And (GroupName = DEFAULT_GROUP_ADMIN) And (val(m_GrdArr(i, CN_USER_ID)) = 1) Then
                  ShowMsg Format_MSG(MSG_SEC_ERR_0019, m_GrdArr(i, CN_USER_NAME)), vbInformation
                  mLock.UnlockUI
                  Exit Sub
               End If
               
               ReDim Preserve m_lRowIndex(0 To SelectCount)
               m_lRowIndex(SelectCount) = i
               SelectCount = SelectCount + 1
            End If
         Next i
         If SelectCount = 0 Then
            ShowMsg MSG_SEC_ERR_0020, vbInformation
            mLock.UnlockUI
            Exit Sub
         End If
         RetVal = ev_RET_OK
         Me.Hide
      Case 2 'Cancel
         RetVal = ev_RET_CANCEL
         Me.Hide
   End Select
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   mLock.UnlockUI
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Public Property Get UserID(ByVal Row As Long) As String
On Error GoTo ErrHandle
   UserID = m_GrdArr(m_lRowIndex(Row), CN_USER_ID)
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_UserID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_UserID", gErrhandler.LastErrMsg
End Property





Private Sub Form_Activate()
On Error GoTo ErrHandle
   Static f As Integer
   Dim s As String

   If f <> 0 Then Exit Sub
   
   f = 1
   m_OldMP = Screen.MousePointer
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   Call Init_Grid
   If Not List_User(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   Err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Load()
On Error GoTo ErrHandle
   SYS_RemoveMenus Me.hwnd, False, False, True, True, True, True, True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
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
   Err.Raise gErrhandler.LastErrNo, "Form_QueryUnload", gErrhandler.LastErrMsg
End Sub




Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set m_GrdArr = Nothing
   Set m_GrdEx = Nothing
   Screen.MousePointer = m_OldMP
   Set frmUserList2 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


