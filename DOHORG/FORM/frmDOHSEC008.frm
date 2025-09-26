VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmDOHSEC008 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ข้อมูล Common Property"
   ClientHeight    =   8175
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   8175
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Tag             =   "0"
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "หน้าหลัก"
      Height          =   360
      Index           =   1
      Left            =   9735
      MaskColor       =   &H80000012&
      TabIndex        =   2
      Top             =   7700
      WhatsThisHelpID =   1
      Width           =   1170
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "จัดเก็บ"
      Enabled         =   0   'False
      Height          =   360
      Index           =   0
      Left            =   930
      MaskColor       =   &H80000012&
      TabIndex        =   0
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   7155
      Left            =   900
      TabIndex        =   1
      Top             =   300
      Width           =   10005
      _ExtentX        =   17648
      _ExtentY        =   12621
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
      Column(1)       =   "frmDOHSEC008.frx":0000
      Column(2)       =   "frmDOHSEC008.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDOHSEC008.frx":016C
      FormatStyle(2)  =   "frmDOHSEC008.frx":0228
      FormatStyle(3)  =   "frmDOHSEC008.frx":0384
      FormatStyle(4)  =   "frmDOHSEC008.frx":0434
      FormatStyle(5)  =   "frmDOHSEC008.frx":04E8
      FormatStyle(6)  =   "frmDOHSEC008.frx":05C0
      ImageCount      =   0
      PrinterProperties=   "frmDOHSEC008.frx":0678
   End
End
Attribute VB_Name = "frmDOHSEC008"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmDOHSEC008"
Private Const OBJECT_CODE = "ORGS005"

Private mLock As clsLockUI
Private m_arr As CgrdArray
Private WithEvents m_grd As CGridEX
Attribute m_grd.VB_VarHelpID = -1
Private m_sCommonName As String
Private Const CN_GROUP_NO = 0
Private Const CN_COMMON_NAME = 1
Private Const CN_COMMON_VALUE = 2
Private Const CN_REMARK = 3
Private Const CN_CREATE_USER = 4
Private Const CN_CREATE_DATETIME = 5
Private Const CN_UPDATE_USER = 6
Private Const CN_UPDATE_DATETIME = 7
Private Const CN_COL_COUNT = 8

Public Property Get ObjCode()
On Error GoTo ErrHandle
   ObjCode = OBJECT_CODE
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property

Private Sub init_grid()
On Error GoTo ErrHandle
Dim col As JSColumn

   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = IIf(val(cmdTaskbar(0).Tag) > 0, True, False)
   
   GridEX1.Columns.Clear
   Set col = GridEX1.Columns.Add("กลุ่ม", jgexText, jgexEditTextBox)
   col.Width = 300
   col.MaxLength = 9
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   
   Set col = GridEX1.Columns.Add("ชื่อ", jgexText, jgexEditTextBox)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   
   Set col = GridEX1.Columns.Add("ค่าข้อมูล", jgexText, jgexEditTextBox)
   col.Width = 1000
   col.MaxLength = 100
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   
   Set col = GridEX1.Columns.Add("หมายเหตุ", jgexText, jgexEditTextBox)
   col.Width = 1000
   col.MaxLength = 250
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   
   Set m_arr = New CgrdArray
   m_arr.Init CN_COL_COUNT
   Set m_grd = New CGridEX
   Call m_grd.InitObject(GridEX1, m_arr, , True)
   If val(cmdTaskbar(0).Tag) > 0 Then
      m_grd.Prompt_Clear
      m_grd.Prompt_Add 1, True
      m_grd.Prompt_Add 3, True
      m_grd.Prompt_Add 4, True
   End If
   m_grd.ColumnFormat(1) = cfInteger
   
   Theme_SetGrid m_grd
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "init_grid")
   Err.Raise gErrhandler.LastErrNo, "init_grid", gErrhandler.LastErrMsg
End Sub


Private Function ORG_LstCommonProp(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim n As Long, i As Long, Row As Long
   Dim arr(0 To CN_COL_COUNT - 1)
   
   ORG_LstCommonProp = False
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("ORG_LstCommonProp", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   Row = GridEX1.RowIndex(GridEX1.Row)
   m_arr.Clear
   For i = 0 To n - 1
      arr(CN_COMMON_NAME) = g_SASC.GetValue("COMMON_NAME", i)
      arr(CN_COMMON_VALUE) = g_SASC.GetValue("COMMON_VALUE", i)
      arr(CN_GROUP_NO) = g_SASC.GetValue("GROUP_NO", i)
      arr(CN_REMARK) = g_SASC.GetValue("REMARK", i)
      arr(CN_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
      arr(CN_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
      arr(CN_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
      arr(CN_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
      'If m_sCommonName = arr(CN_COMMON_NAME) Then
      '   row = i + 1
      'End If
      m_arr.Add arr
   Next i
   
   m_grd.Rebind
   GridEX1.MoveToRowIndex Row
   
   ORG_LstCommonProp = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_LstCommonProp")
   Err.Raise gErrhandler.LastErrNo, "ORG_LstCommonProp", gErrhandler.LastErrMsg
End Function

Private Sub ORG_UpdCommonProp()
On Error GoTo ErrHandle
   Dim ErrMsg As String
   Dim s As String
   Dim Row As Long, col As Long
   

   Row = GridEX1.RowIndex(GridEX1.Row)
   If Row = 0 Then
      ShowMsg MSG_ORG_ERR_0052, vbInformation, g_SASC.fmtDBErrMsg
      Exit Sub
   End If
   
   'Validate Data
   If Not Validate_Data(Row, ErrMsg, col) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      mLock.UnlockUI
      m_grd.PromptForEdit Row, col
      Exit Sub
   End If
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo DISPLAY_ERR
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo DISPLAY_ERR
   If Not SASC_AddValue("RECORD_COUNT", "1", ErrMsg) Then GoTo DISPLAY_ERR
   If Not SASC_AddValue("COMMON_NAME", m_arr(Row, CN_COMMON_NAME), ErrMsg, 0) Then GoTo DISPLAY_ERR
   If Not SASC_AddValue("COMMON_VALUE", m_arr(Row, CN_COMMON_VALUE), ErrMsg, 0) Then GoTo DISPLAY_ERR
   If Not SASC_AddValue("GROUP_NO", m_arr(Row, CN_GROUP_NO), ErrMsg, 0) Then GoTo DISPLAY_ERR
   If Not SASC_AddValue("REMARK", m_arr(Row, CN_REMARK), ErrMsg, 0) Then GoTo DISPLAY_ERR

   If Not SASC_CallService("ORG_UpdCommonProp", ErrMsg, g_lTOTrans) Then GoTo DISPLAY_ERR
   If Not SASC_RetOK(ErrMsg) Then GoTo DISPLAY_ERR
   
   If Not ORG_LstCommonProp(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   ShowMsg MSG_ORG_ERR_0060, vbInformation, g_SASC.fmtDBErrMsg
BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_UpdCommonProp")
   Err.Raise gErrhandler.LastErrNo, "ORG_UpdCommonProp", gErrhandler.LastErrMsg
End Sub



Private Function Assign_Permission(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   
   Assign_Permission = False
         
   'Prepair service input
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", g_UserInfo.AppID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", g_UserInfo.AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_CODE", OBJECT_CODE, ErrMsg) Then Exit Function
   
   'Call service
   If Not SASC_CallService("SEC_GetPermission", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      Select Case g_SASC.GetValue("SERVICE_CODE", i)
         Case "EDIT"
            cmdTaskbar(0).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(0).Enabled = cmdTaskbar(0).Tag
      End Select
   Next i
   
   Assign_Permission = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Assign_Permission")
   Err.Raise gErrhandler.LastErrNo, "Assign_Permission", gErrhandler.LastErrMsg
End Function
Private Function Validate_Data(ByVal Row As Long, ByRef ErrMsg As String, ByRef ErrCol As Long) As Boolean
On Error GoTo ErrHandle
   Validate_Data = False
   
   If Not IsNumeric(m_arr(Row, CN_GROUP_NO)) Then
      ErrMsg = MSG_ORG_ERR_0059
      mLock.UnlockUI
      ErrCol = 1
      Exit Function
   End If
   
   If Not Validate_Range(m_arr(Row, CN_GROUP_NO), 1, 9, "กลุ่ม", ErrMsg) Then
      ErrCol = 1
      Exit Function
   End If
   
   If Not Validate_Range(m_arr(Row, CN_COMMON_VALUE), 1, 100, "ค่าข้อมูล", ErrMsg) Then
      ErrCol = 3
      Exit Function
   End If
   
   If Not Validate_Range(m_arr(Row, CN_REMARK), 0, 250, "หมายเหตุ", ErrMsg) Then
      ErrCol = 4
      Exit Function
   End If
   
   Validate_Data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub cmdTaskbar_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim s As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0
         Call ORG_UpdCommonProp
         
      Case 1 'unload
         mLock.UnlockUI
         Unload Me
         Exit Sub
   End Select
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTaskbar_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim s As String
   
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   
   
   If Not Assign_Permission(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   Call init_grid
   
   
   If Not ORG_LstCommonProp(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   DoEvents
   m_grd.Refresh
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set m_arr = Nothing
   Set m_grd = Nothing
   frmMain2.lblStatusbar(2).Caption = "หน้าจอ : " & frmMain2.Caption
   frmMain2.ZOrder
   Set frmDOHSEC008 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub GridEX1_BeforeUpdate(ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle
   Dim Row As Long
   
   Row = GridEX1.RowIndex(GridEX1.Row)
   If Row = 0 Then
      m_sCommonName = ""
   Else
      m_sCommonName = m_arr(Row, CN_COMMON_NAME)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_BeforeUpdate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


