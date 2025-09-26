VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHSEC003_2 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "จัดการกลุ่มผู้ใช้และสิทธิ์"
   ClientHeight    =   8175
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8175
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Appearance      =   0  'Flat
      Caption         =   "ออก"
      Height          =   360
      Left            =   9750
      MaskColor       =   &H80000012&
      TabIndex        =   5
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "เพิ่ม"
      Height          =   360
      Index           =   0
      Left            =   855
      MaskColor       =   &H80000012&
      TabIndex        =   3
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ดึงออก"
      Height          =   360
      Index           =   1
      Left            =   2115
      MaskColor       =   &H80000012&
      TabIndex        =   4
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin GridEX20.GridEX GridEX2 
      Height          =   5670
      Left            =   930
      TabIndex        =   2
      Top             =   1905
      Width           =   10005
      _ExtentX        =   17648
      _ExtentY        =   10001
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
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
      Column(1)       =   "frmDOHSEC003_2.frx":0000
      Column(2)       =   "frmDOHSEC003_2.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDOHSEC003_2.frx":016C
      FormatStyle(2)  =   "frmDOHSEC003_2.frx":0228
      FormatStyle(3)  =   "frmDOHSEC003_2.frx":0384
      FormatStyle(4)  =   "frmDOHSEC003_2.frx":0434
      FormatStyle(5)  =   "frmDOHSEC003_2.frx":04E8
      FormatStyle(6)  =   "frmDOHSEC003_2.frx":05C0
      ImageCount      =   0
      PrinterProperties=   "frmDOHSEC003_2.frx":0678
   End
   Begin SmartUI.SUIFrame fraLogin 
      Height          =   1320
      Left            =   930
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   180
      Width           =   4395
      _ExtentX        =   7752
      _ExtentY        =   2328
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   8421504
      bordercolor1    =   4210816
      bordercolor2    =   4210816
      bordercolor3    =   16384
      backcolor       =   16777215
      backstyle       =   1
      Begin SmartUI.SUITextCtrl txtAppName 
         Height          =   345
         Left            =   315
         TabIndex        =   0
         Top             =   360
         Width           =   3810
         _ExtentX        =   6720
         _ExtentY        =   609
         enabled         =   "False"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "ชื่อระบบงาน "
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtGroupName 
         Height          =   345
         Left            =   315
         TabIndex        =   1
         Top             =   705
         Width           =   3810
         _ExtentX        =   6720
         _ExtentY        =   609
         enabled         =   "False"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "ชื่อกลุ่มผู้ใช้ "
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "รายชื่อผู้ใช้ในกลุ่ม"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   3
      Left            =   932
      TabIndex        =   6
      Top             =   1575
      Width           =   1605
   End
End
Attribute VB_Name = "frmDOHSEC003_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmDOHSEC003_2"
Private Const OBJECT_CODE As String = "SECS004"
Private mLock As clsLockUI

Private m_arr As CgrdArray
Private m_grd As CGridEX
Public m_Parent As Form
Public AppID As String
Public AppName As String
Public GroupID As String
Public GroupName As String
Public PermAdd As Boolean
Public PermRemove As Boolean

Private Const CN_USER_NAME = 0
Private Const CN_USER_NAME_EX = 1
Private Const CN_ORG_NAME = 2
Private Const CN_USER_ID = 3
Private Const CN_COL_COUNT = 4

Public Property Get ObjCode()
   ObjCode = OBJECT_CODE
End Property

Private Function List_UserGroup(ByRef ErrMsg As String) As Boolean
   Dim n As Long, i As Long
   Dim arr(0 To CN_COL_COUNT - 1) As String
   Dim f As Long
   List_UserGroup = False

   m_arr.Clear
   'Input Param
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", AppID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("GROUP_ID", GroupID, ErrMsg) Then Exit Function
   
   'Call service
   If Not SASC_CallService("SEC_LstUserGroup", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
      
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      arr(CN_USER_NAME) = g_SASC.GetValue("USER_NAME", i)
      arr(CN_USER_NAME_EX) = g_SASC.GetValue("FIRSTNAME", i) & " " & g_SASC.GetValue("LASTNAME", i)
      arr(CN_ORG_NAME) = g_LkOrg.Value(g_SASC.GetValue("ORG_ID", i), "ORG_NAME")
      arr(CN_USER_ID) = g_SASC.GetValue("USER_ID", i)
      m_arr.Add arr
   Next i
    
   m_grd.Rebind
   
   List_UserGroup = True
End Function

Private Function UserGroup_Add(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim frm As frmUserList
   Dim n As Long, i As Long
   Dim UserID As Variant
   Dim Dic As Dictionary
   
   UserGroup_Add = False
   Set frm = New frmUserList
   frm.Mode = 1
   For i = 0 To m_arr.ItemCount - 1
      Call frm.AddUserList(m_arr(i + 1, CN_USER_ID))
   Next i
   frm.Show vbModal
   If frm.RetVal = ev_RET_CANCEL Then
      UserGroup_Add = True
      Unload frm
      Exit Function
   End If
   
   'Check duplicate user
   Set Dic = CreateObject("Scripting.Dictionary")
   For i = 1 To m_arr.ItemCount
      Dic.Add "K" & m_arr(i, CN_USER_ID), m_arr(i, CN_USER_ID)
   Next i
   For i = 0 To frm.SelectCount - 1
      If Len(Dic("K" & frm.UserID(i))) = 0 Then
         Dic("K" & frm.UserID(i)) = frm.UserID(i)
      End If
   Next i
   Unload frm
   
   n = Dic.count
   UserID = Dic.Items
   
   
   'Input Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("GROUP_ID", GroupID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("FLAG", "A", ErrMsg) Then Exit Function
   If Not SASC_AddValue("RECORD_COUNT", CStr(n), ErrMsg) Then Exit Function
   For i = 0 To n - 1
      If Not SASC_AddValue("UPDATE_USER_ID", CStr(UserID(i)), ErrMsg, i) Then Exit Function
   Next i
   
   'Call service
   If Not SASC_CallService("SEC_UpdUserGroup", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
      
   UserGroup_Add = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UserGroup_Add")
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   Err.Raise gErrhandler.LastErrNo, "UserGroup_Add", gErrhandler.LastErrMsg
End Function

Private Function UserGroup_Remove(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim frm As frmUserList2
   Dim n As Long, i As Long, j As Long
         
   UserGroup_Remove = False
   
   Set frm = New frmUserList2
   frm.AppID = AppID
   frm.GroupID = GroupID
   frm.GroupName = GroupName
   frm.Show vbModal
   If frm.RetVal = ev_RET_CANCEL Then
      UserGroup_Remove = True
      Unload frm
      Exit Function
   End If
   n = frm.SelectCount
   For i = 0 To n - 1
      For j = 0 To m_arr.ItemCount - 1
         If frm.UserID(i) = val(m_arr(j + 1, CN_USER_ID)) Then
            m_arr.Remove j + 1
            Exit For
         End If
      Next j
   Next i
   Unload frm
         
   
   'Input Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("GROUP_ID", GroupID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("FLAG", "D", ErrMsg) Then Exit Function
   If Not SASC_AddValue("RECORD_COUNT", CStr(m_arr.ItemCount), ErrMsg) Then Exit Function
   For i = 0 To m_arr.ItemCount - 1
      If Not SASC_AddValue("UPDATE_USER_ID", m_arr(i + 1, CN_USER_ID), ErrMsg, i) Then Exit Function
   Next i
   
   'Call service
   If Not SASC_CallService("SEC_UpdUserGroup", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
      
   UserGroup_Remove = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UserGroup_Remove")
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   Err.Raise gErrhandler.LastErrNo, "UserGroup_Remove", gErrhandler.LastErrMsg
End Function


Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim s As String
   
   mLock.LockUI
   Select Case Index
      Case 0 'Add
         If UserGroup_Add(s) Then
            If Not List_UserGroup(s) Then
               ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
            End If
         Else
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         End If
         
      Case 1 'Remove
         If UserGroup_Remove(s) Then
            If Not List_UserGroup(s) Then
               ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
            End If
         Else
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         End If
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

Private Sub Init_Grid()
On Error GoTo ErrHandle
Dim col As JSColumn

   GridEX2.AllowAddNew = False
   GridEX2.AllowDelete = False
   GridEX2.AllowEdit = False
   
   GridEX2.Columns.Clear
   Set col = GridEX2.Columns.Add("ชื่อผู้ใช้", jgexText, jgexEditTextBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
      
   Set col = GridEX2.Columns.Add("ชื่อ - สกุล", jgexText, jgexEditTextBox)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   
   Set col = GridEX2.Columns.Add("ชื่อหน่วยงาน", jgexText, jgexEditTextBox)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   
   Set m_arr = New CgrdArray
   m_arr.Init CN_COL_COUNT
   Set m_grd = New CGridEX
   Call m_grd.InitObject(GridEX2, m_arr, , True)
   Theme_SetGrid m_grd
   m_grd.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Grid")
   Err.Raise gErrhandler.LastErrNo, "Init_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim s As String
   
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   Call Init_Grid
   txtAppName.Text = AppName
   txtGroupName.Text = GroupName
   cmdAct(0).Enabled = PermAdd
   cmdAct(1).Enabled = PermRemove
   If Not List_UserGroup(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set m_arr = Nothing
   Set m_grd = Nothing
   m_Parent.ZOrder
   Set m_Parent = Nothing
   Set frmDOHSEC003_2 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


