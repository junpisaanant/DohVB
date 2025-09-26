VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmOrgList 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "เลือกหน่วยงาน"
   ClientHeight    =   5505
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5895
   Icon            =   "frmOrgList.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   5895
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   1
      Left            =   3015
      MaskColor       =   &H80000012&
      TabIndex        =   7
      Top             =   5010
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Height          =   360
      Index           =   0
      Left            =   1680
      MaskColor       =   &H80000012&
      TabIndex        =   6
      Top             =   5010
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin SmartUI.SUIFrame frmLogin 
      Height          =   1140
      Left            =   225
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   180
      Width           =   5415
      _ExtentX        =   9551
      _ExtentY        =   2011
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
      bordercolor1    =   0
      bordercolor2    =   16777215
      bordercolor3    =   16777215
      backcolor       =   16777215
      backstyle       =   1
      Begin VB.CommandButton cmdSearch 
         Appearance      =   0  'Flat
         Caption         =   "ค้นหา"
         Height          =   360
         Index           =   0
         Left            =   4125
         MaskColor       =   &H80000012&
         TabIndex        =   3
         Top             =   210
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdSearch 
         Appearance      =   0  'Flat
         Caption         =   "ล้างเงื่อนไข"
         Height          =   360
         Index           =   1
         Left            =   4125
         MaskColor       =   &H80000012&
         TabIndex        =   4
         Top             =   645
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin SmartUI.SUITextCtrl txtOrgCode 
         Height          =   345
         Left            =   135
         TabIndex        =   0
         Top             =   210
         Width           =   1830
         _ExtentX        =   3228
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "3"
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
         caption         =   "รหัสหน่วยงาน :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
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
         tabonenter      =   0   'False
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtOrgName 
         Height          =   345
         Left            =   135
         TabIndex        =   2
         Top             =   555
         Width           =   3975
         _ExtentX        =   7011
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
         captionwidth    =   "1200"
         caption         =   "ชื่อหน่วยงาน :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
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
         tabonenter      =   0   'False
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtOrgSubCode 
         Height          =   345
         Left            =   1935
         TabIndex        =   1
         Top             =   210
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "2"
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
         captionwidth    =   "0"
         caption         =   "รหัสหน่วยงาน :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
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
         tabonenter      =   0   'False
         locked          =   0   'False
         appearance      =   0
      End
   End
   Begin GridEX20.GridEX GridEX2 
      Height          =   3435
      Left            =   225
      TabIndex        =   5
      Top             =   1410
      Width           =   5415
      _ExtentX        =   9551
      _ExtentY        =   6059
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
      Column(1)       =   "frmOrgList.frx":000C
      Column(2)       =   "frmOrgList.frx":00D4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmOrgList.frx":0178
      FormatStyle(2)  =   "frmOrgList.frx":0234
      FormatStyle(3)  =   "frmOrgList.frx":0390
      FormatStyle(4)  =   "frmOrgList.frx":0440
      FormatStyle(5)  =   "frmOrgList.frx":04F4
      FormatStyle(6)  =   "frmOrgList.frx":05CC
      ImageCount      =   0
      PrinterProperties=   "frmOrgList.frx":0684
   End
End
Attribute VB_Name = "frmOrgList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Const MODULE_NAME = "frmOrgList"

Private Const CN_ORG_CODEX& = 0
Private Const CN_ORG_NAME& = 1
Private Const CN_ORG_ID& = 2
Private Const CN_ORG_CODE& = 3
Private Const CN_ORG_SUBCODE& = 4
Private Const CN_COLUMN_COUNT& = 5

Private m_arr As CgrdArray
Private WithEvents m_GrdEx As CGridEX
Attribute m_GrdEx.VB_VarHelpID = -1
Private mLock As clsLockUI
Private m_lLastMP As Long
Public RetVal As eRetValue
Public RetID As String
Public RetCode As String
Public RetSubCode As String
Public RetName As String
Public OrgLevel As String
Public OrgIntType As String

Private Function SearchOrg(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim i As Long, n As Long
Dim arr(0 To CN_COLUMN_COUNT - 1) As String
Dim sCode As String, sSubCode  As String, sName As String
   SearchOrg = False
   
   sCode = Trim$(txtOrgCode.Text)
   sSubCode = Trim$(txtOrgSubCode.Text)
   sName = Trim$(txtOrgName.Text)
   
   If Not SASC_AddValue("USER_ID", CStr(g_UserInfo.UserID), ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("STATUS", CODE_STATUS_E, ErrMsg) Then Exit Function
   If Len(sCode) > 0 Then
      sCode = Replace(sCode, "*", "%")
      If Not SASC_AddValue("ORG_CODE", sCode, ErrMsg) Then Exit Function
   End If
   If Len(sName) > 0 Then
      sName = Replace(sName, "*", "%")
      If Not SASC_AddValue("ORG_NAME", sName, ErrMsg) Then Exit Function
   End If
   If Len(OrgLevel) > 0 Then
      If Not SASC_AddValue("ORG_LEVEL", OrgLevel, ErrMsg) Then Exit Function
   End If
   If Len(OrgIntType) > 0 Then
      If Not SASC_AddValue("ORG_INT_TYPE", OrgIntType, ErrMsg) Then Exit Function
   End If
   If Len(sSubCode) > 0 Then
      If Not SASC_AddValue("ORG_SUBCODE", sSubCode, ErrMsg) Then Exit Function
   End If
   
   m_arr.Clear
   m_GrdEx.Rebind
   
   'Call service
   If Not SASC_CallService("ORG_LstOrg", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function

   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      arr(CN_ORG_CODE) = g_SASC.GetValue("ORG_CODE", i)
      arr(CN_ORG_NAME) = g_SASC.GetValue("ORG_NAME", i)
      arr(CN_ORG_ID) = g_SASC.GetValue("ORG_ID", i)
      arr(CN_ORG_SUBCODE) = g_SASC.GetValue("ORG_SUBCODE", i)
      arr(CN_ORG_CODEX) = arr(CN_ORG_CODE) & "-" & arr(CN_ORG_SUBCODE)
      Call m_arr.Add(arr)
   Next i
   m_GrdEx.Rebind
   If n = 0 Then
      ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0033, "หน่วยงาน")
      Exit Function
   End If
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
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, "หน่วยงาน"), vbInformation
            mLock.UnlockUI
            Exit Sub
         End If
         RetCode = m_arr(GridEX2.RowIndex(GridEX2.Row), CN_ORG_CODE)
         RetName = m_arr(GridEX2.RowIndex(GridEX2.Row), CN_ORG_NAME)
         RetID = m_arr(GridEX2.RowIndex(GridEX2.Row), CN_ORG_ID)
         RetSubCode = m_arr(GridEX2.RowIndex(GridEX2.Row), CN_ORG_SUBCODE)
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

Private Sub cmdSearch_Click(Index As Integer)
On Error GoTo ErrHandle
Dim s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0 'SearchOrg
         If Not SearchOrg(s) Then
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         End If
   
      Case 1  'Clear
         txtOrgCode.Text = ""
         txtOrgSubCode.Text = ""
         txtOrgName.Text = ""
         m_arr.Clear
         m_GrdEx.Rebind
   End Select
   mLock.UnlockUI
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
Static f As Integer
   If f = 0 Then
      f = 1
      m_lLastMP = Screen.MousePointer
      Set mLock = New clsLockUI
      Call mLock.Init(Me)
      Call Theme_SetForm(Me)
      Call Init_Grid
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


Private Sub Form_Load()
On Error Resume Next
   SYS_RemoveMenus Me.hWnd, False, False, True, True, True, True, True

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
   Set m_GrdEx = Nothing
   Set frmOrgList = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub Init_Grid()
On Error GoTo ErrHandle
Dim col As JSColumn
Dim arr(0 To CN_COLUMN_COUNT - 1) As String
   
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
   m_arr.Init (CN_COLUMN_COUNT)
   
   Set m_GrdEx = New CGridEX
   Call m_GrdEx.InitObject(GridEX2, m_arr, , True)
   m_GrdEx.Rebind
   
   Call Theme_SetGrid(m_GrdEx)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "init_grid")
   Err.Raise gErrhandler.LastErrNo, "init_grid", gErrhandler.LastErrMsg
End Sub

Private Sub m_grdex_RowDbClick(ByVal RowIndex As Long)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If GridEX2.Row <= 0 Then
       ShowMsg MSG_SEC_ERR_0034, vbInformation
       mLock.UnlockUI
       Exit Sub
    End If
    RetCode = m_arr(GridEX2.RowIndex(GridEX2.Row), CN_ORG_CODE)
    RetName = m_arr(GridEX2.RowIndex(GridEX2.Row), CN_ORG_NAME)
    RetID = m_arr(GridEX2.RowIndex(GridEX2.Row), CN_ORG_ID)
    RetSubCode = m_arr(GridEX2.RowIndex(GridEX2.Row), CN_ORG_SUBCODE)
    RetVal = ev_RET_OK
    mLock.UnlockUI
    Me.Hide
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "m_grdex_RowDbClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

