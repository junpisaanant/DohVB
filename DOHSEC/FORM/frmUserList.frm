VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmUserList 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "เลือกผู้ใช้"
   ClientHeight    =   5625
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8715
   ClipControls    =   0   'False
   Icon            =   "frmUserList.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5625
   ScaleWidth      =   8715
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   2
      Left            =   4440
      MaskColor       =   &H80000012&
      TabIndex        =   9
      Top             =   5130
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Height          =   360
      Index           =   1
      Left            =   3105
      MaskColor       =   &H80000012&
      TabIndex        =   8
      Top             =   5130
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "เลือกทั้งหมด"
      Height          =   360
      Index           =   0
      Left            =   225
      MaskColor       =   &H80000012&
      TabIndex        =   7
      Top             =   5130
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin SmartUI.SUIFrame SUIFrame1 
      Height          =   1500
      Left            =   225
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   300
      Width           =   8220
      _ExtentX        =   14499
      _ExtentY        =   2646
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   0
      bordercolor1    =   4210752
      bordercolor2    =   8421504
      bordercolor3    =   14737632
      backcolor       =   16777215
      backstyle       =   1
      Begin VB.CommandButton cmdSearch 
         Appearance      =   0  'Flat
         Caption         =   "ค้นหา"
         Height          =   360
         Index           =   0
         Left            =   6840
         MaskColor       =   &H80000012&
         TabIndex        =   4
         Top             =   300
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdSearch 
         Appearance      =   0  'Flat
         Caption         =   "ล้างเงื่อนไข"
         Height          =   360
         Index           =   1
         Left            =   6840
         MaskColor       =   &H80000012&
         TabIndex        =   5
         Top             =   705
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   0
         Left            =   360
         TabIndex        =   1
         Top             =   645
         Width           =   2835
         _ExtentX        =   5001
         _ExtentY        =   609
         enabled         =   "True"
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
         captionwidth    =   "1000"
         caption         =   "ชื่อผู้ใช้ :"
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
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   1
         Left            =   360
         TabIndex        =   2
         Top             =   990
         Width           =   2835
         _ExtentX        =   5001
         _ExtentY        =   609
         enabled         =   "True"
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
         captionwidth    =   "1000"
         caption         =   "ชื่อจริง :"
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
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   2
         Left            =   3135
         TabIndex        =   3
         Top             =   990
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   609
         enabled         =   "True"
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
         captionwidth    =   "1000"
         caption         =   "นามสกุล :"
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
      Begin DOHSEC.ucrLookupOrg usrOrg 
         Height          =   375
         Left            =   45
         TabIndex        =   0
         Top             =   270
         Width           =   6765
         _ExtentX        =   11933
         _ExtentY        =   661
         clr_bk          =   16777215
         caption         =   "หน่วยงาน :"
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3150
      Left            =   225
      TabIndex        =   6
      Top             =   1890
      Width           =   8250
      _ExtentX        =   14552
      _ExtentY        =   5556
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
      Column(1)       =   "frmUserList.frx":000C
      Column(2)       =   "frmUserList.frx":00D4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmUserList.frx":0178
      FormatStyle(2)  =   "frmUserList.frx":0234
      FormatStyle(3)  =   "frmUserList.frx":0390
      FormatStyle(4)  =   "frmUserList.frx":0440
      FormatStyle(5)  =   "frmUserList.frx":04F4
      FormatStyle(6)  =   "frmUserList.frx":05CC
      ImageCount      =   0
      PrinterProperties=   "frmUserList.frx":0684
   End
End
Attribute VB_Name = "frmUserList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmUserList"
Private mLock As clsLockUI
Private m_arr As CgrdArray
Private WithEvents m_grd As CGridEX
Attribute m_grd.VB_VarHelpID = -1
Private m_OldMP As Long
Private m_usr As Dictionary

Private m_lRowIndex() As Long
Public RetVal  As eRetValue
Public Mode As Long '1=User Group, Individual User
Public SelectCount As Long
Public APP_ID As String

Private Const CN_SELECT_ROW = 0
Private Const CN_USER_NAME = 1
Private Const CN_FIRSTLAST_NAME = 2
Private Const CN_ORG_NAME = 3
Private Const CN_USER_ID = 4
Private Const CN_ORG_ID = 5
Private Const CN_COL_COUNT = 6

Public Sub AddUserList(ByVal UserID As Long)
On Error GoTo ErrHandle
   If m_usr Is Nothing Then
      Set m_usr = Create_Dictionary
   End If
   m_usr.Add "K" & UserID, UserID
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddUserList")
   Err.Raise gErrhandler.LastErrNo, "AddUserList", gErrhandler.LastErrMsg
End Sub

Private Sub Init_Control()
On Error GoTo ErrHandle
Dim col As JSColumn
   
   If Mode = 2 Then
      cmdAct(0).Visible = False
   End If
   
   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = IIf(Mode = 1, True, False)
   
   GridEX1.Columns.Clear
   
   Set col = GridEX1.Columns.Add("เลือก", jgexCheckBox, jgexEditCheckBox)
   col.Width = 200
   col.HeaderAlignment = jgexAlignCenter
   If Mode = 2 Then
      col.Visible = False
   End If
   
   Set col = GridEX1.Columns.Add("ชื่อผู้ใช้", jgexText, jgexEditNone)
   col.Width = 600
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   col.Selectable = False
   
   Set col = GridEX1.Columns.Add("ชื่อ - สกุล", jgexText, jgexEditNone)
   col.Width = 1200
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   col.Selectable = False
   
   Set col = GridEX1.Columns.Add("ชื่อหน่วยงาน", jgexText, jgexEditNone)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   col.Selectable = False
   
   Set m_arr = New CgrdArray
   m_arr.Init CN_COL_COUNT
   Set m_grd = New CGridEX
   Call m_grd.InitObject(GridEX1, m_arr, , True)
   Call m_grd.Prompt_Add(1, True)
   Theme_SetGrid m_grd
   
   m_grd.Rebind
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Control")
   Err.Raise gErrhandler.LastErrNo, "Init_Control", gErrhandler.LastErrMsg
End Sub

Public Property Get UserID(ByVal Row As Long) As String
On Error GoTo ErrHandle
   UserID = m_arr(m_lRowIndex(Row), CN_USER_ID)
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_UserID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_UserID", gErrhandler.LastErrMsg
End Property


Public Property Get UserName(ByVal Row As Long) As String
On Error GoTo ErrHandle
   UserName = m_arr(m_lRowIndex(Row), CN_USER_NAME)
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_UserName")
   Err.Raise gErrhandler.LastErrNo, "PropGet_UserName", gErrhandler.LastErrMsg
End Property



Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim i As Long
   mLock.LockUI
   Select Case Index
      Case 0 'Select All
         For i = 1 To m_arr.ItemCount
            m_arr(i, CN_SELECT_ROW) = "-1"
         Next i
         m_grd.Rebind
      Case 1 'OK
         If Mode = 1 Then
            SelectCount = 0
            For i = 1 To m_arr.ItemCount
               If val(m_arr(i, CN_SELECT_ROW)) <> 0 Then
                  ReDim Preserve m_lRowIndex(0 To SelectCount)
                  m_lRowIndex(SelectCount) = i
                  SelectCount = SelectCount + 1
               End If
            Next i
            If SelectCount = 0 Then
               ShowMsg MSG_SEC_ERR_0021, vbInformation
               mLock.UnlockUI
               Exit Sub
            End If
         Else
            If GridEX1.Row <= 0 Then
               ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0031, "ผู้ใช้"), vbInformation
               mLock.UnlockUI
               Exit Sub
            End If
            ReDim Preserve m_lRowIndex(0 To 0)
            m_lRowIndex(0) = GridEX1.RowIndex(GridEX1.Row)
            SelectCount = 1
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

Private Function Search_User(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   Dim arr(0 To CN_COL_COUNT - 1) As String
   Dim s As String
   Search_User = False
   
   If Not SASC_AddValue("USER_ID", CStr(g_UserInfo.UserID), ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Len(usrOrg.ORG_CODE) > 0 Then
      If Not SASC_AddValue("ORG_CODE", usrOrg.ORG_CODE, ErrMsg) Then Exit Function
   End If
   If Len(txtUser(0).Text) > 0 Then
      s = Replace(txtUser(0).Text, "*", "%")
      If Not SASC_AddValue("SEARCH_USER_NAME", s, ErrMsg) Then Exit Function
   End If
   If Len(txtUser(1).Text) > 0 Then
      s = Replace(txtUser(1).Text, "*", "%")
      If Not SASC_AddValue("FIRSTNAME", s, ErrMsg) Then Exit Function
   End If
   If Len(txtUser(2).Text) > 0 Then
      s = Replace(txtUser(2).Text, "*", "%")
      If Not SASC_AddValue("LASTNAME", s, ErrMsg) Then Exit Function
   End If
   If Len(APP_ID) > 0 Then
      If Not SASC_AddValue("SEARCH_APP_ID", APP_ID, ErrMsg) Then Exit Function
   End If
   'Call service
   If Not SASC_CallService("ORG_LstUser", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   m_arr.Clear
   
   For i = 0 To n - 1
      arr(CN_SELECT_ROW) = "0"
      arr(CN_USER_NAME) = g_SASC.GetValue("USER_NAME", i)
      arr(CN_FIRSTLAST_NAME) = g_SASC.GetValue("FIRSTNAME", i) & " " & g_SASC.GetValue("LASTNAME", i)
      arr(CN_ORG_NAME) = g_SASC.GetValue("ORG_NAME", i)
      arr(CN_USER_ID) = g_SASC.GetValue("USER_ID", i)
      arr(CN_ORG_ID) = g_SASC.GetValue("ORG_ID", i)
      
      If Not (m_usr Is Nothing) Then
         If Not m_usr.Exists("K" & arr(CN_USER_ID)) Then
            Call m_arr.Add(arr)
         End If
      Else
         Call m_arr.Add(arr)
      End If
   Next i
   
   m_grd.Rebind
   
   If m_arr.ItemCount = 0 Then
      ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0033, "ผู้ใช้")
      Exit Function
   End If
   
   Search_User = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Search_User")
   Err.Raise gErrhandler.LastErrNo, "Search_User", gErrhandler.LastErrMsg
End Function




Private Sub cmdSearch_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim s As String
   
   mLock.LockUI
   
   Select Case Index
      Case 0
         If Not Search_User(s) Then
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         End If
         
      Case 1
         usrOrg.Clear
         txtUser(0).Text = ""
         txtUser(1).Text = ""
         txtUser(2).Text = ""
         m_arr.Clear
         m_grd.Rebind
   End Select
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   mLock.UnlockUI
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Load()
On Error GoTo ErrHandle
   m_OldMP = Screen.MousePointer
   SYS_RemoveMenus Me.hwnd, False, False, True, True, True, True, True
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   Call Init_Control
   Screen.MousePointer = vbDefault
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
   Set m_arr = Nothing
   Set m_grd = Nothing
   If Not (m_usr Is Nothing) Then
      m_usr.RemoveAll
      Set m_usr = Nothing
   End If
   Screen.MousePointer = m_OldMP
   Set frmUserList = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub m_grd_RowDbClick(ByVal RowIndex As Long)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Mode = 2 Then
      If GridEX1.Row <= 0 Then
         ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0031, "ผู้ใช้"), vbInformation
         mLock.UnlockUI
         Exit Sub
      End If
      ReDim Preserve m_lRowIndex(0 To 0)
      m_lRowIndex(0) = GridEX1.RowIndex(GridEX1.Row)
      SelectCount = 1
      RetVal = ev_RET_OK
      Me.Hide
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "m_grd_RowDbClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

