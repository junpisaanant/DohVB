VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmVersionLog 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "เพิ่มจาก Log"
   ClientHeight    =   7935
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10335
   Icon            =   "frmVersionLog.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7935
   ScaleWidth      =   10335
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkSelectAll 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกทั้งหมด"
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   7440
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Appearance      =   0  'Flat
      Caption         =   "ออก"
      Height          =   360
      Left            =   9000
      MaskColor       =   &H80000012&
      TabIndex        =   14
      Top             =   7440
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdImport 
      Appearance      =   0  'Flat
      Caption         =   "นำเขัา"
      Height          =   360
      Left            =   7800
      MaskColor       =   &H80000012&
      TabIndex        =   13
      Top             =   7440
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdDelete 
      Appearance      =   0  'Flat
      Caption         =   "ลบ"
      Height          =   360
      Left            =   6600
      MaskColor       =   &H80000012&
      TabIndex        =   12
      Top             =   7440
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdSearch 
      Appearance      =   0  'Flat
      Caption         =   "ค้นหา"
      Height          =   360
      Left            =   9000
      MaskColor       =   &H80000012&
      TabIndex        =   3
      Top             =   240
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4695
      Left            =   120
      TabIndex        =   4
      Top             =   720
      Width           =   10080
      _ExtentX        =   17780
      _ExtentY        =   8281
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      ColumnAutoResize=   -1  'True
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
      Column(1)       =   "frmVersionLog.frx":000C
      Column(2)       =   "frmVersionLog.frx":00D4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmVersionLog.frx":0178
      FormatStyle(2)  =   "frmVersionLog.frx":0234
      FormatStyle(3)  =   "frmVersionLog.frx":0390
      FormatStyle(4)  =   "frmVersionLog.frx":0440
      FormatStyle(5)  =   "frmVersionLog.frx":04F4
      FormatStyle(6)  =   "frmVersionLog.frx":05CC
      ImageCount      =   0
      PrinterProperties=   "frmVersionLog.frx":0684
   End
   Begin DOHSEC.usrLookupApp2 usrAppCode 
      Height          =   375
      Left            =   3000
      TabIndex        =   1
      Top             =   240
      Width           =   2595
      _ExtentX        =   4577
      _ExtentY        =   661
      clr_bk          =   16777215
      caption         =   "รหัสระบบงาน :"
   End
   Begin SmartUI.SUIFrame SUIFrame1 
      Height          =   1890
      Left            =   120
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   5400
      Width           =   10080
      _ExtentX        =   17780
      _ExtentY        =   3334
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   "รายละเอียด"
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
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   0
         Left            =   480
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   300
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "50"
         inputstyle      =   "7"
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
         captionwidth    =   "1300"
         caption         =   "MAC Address : "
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
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   3
         Left            =   4440
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   990
         Width           =   3495
         _ExtentX        =   6165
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
         captionwidth    =   "1300"
         caption         =   "User Name : "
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
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   4
         Left            =   480
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   1320
         Width           =   3495
         _ExtentX        =   6165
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
         captionwidth    =   "1300"
         caption         =   "IP Address : "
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
         textalignment   =   2
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   5
         Left            =   4440
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   1320
         Width           =   3495
         _ExtentX        =   6165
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
         captionwidth    =   "1300"
         caption         =   "วันที่สร้าง : "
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
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   1
         Left            =   480
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   645
         Width           =   2595
         _ExtentX        =   4577
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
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
         captionwidth    =   "1300"
         caption         =   "รหัสระบบงาน : "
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
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   2
         Left            =   480
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   990
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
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
         captionwidth    =   "1300"
         caption         =   "Version : "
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
         locked          =   -1  'True
         appearance      =   0
      End
   End
   Begin SmartUI.SUITextCtrl txtUserName 
      Height          =   345
      Left            =   0
      TabIndex        =   0
      Top             =   240
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   609
      enabled         =   "True"
      maxlength       =   "0"
      inputstyle      =   "1"
      passwordchar    =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captionwidth    =   "1300"
      caption         =   "User Name : "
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
   Begin SmartUI.SUITextCtrl txtMac 
      Height          =   345
      Left            =   5760
      TabIndex        =   2
      Top             =   240
      Width           =   3135
      _ExtentX        =   5530
      _ExtentY        =   609
      enabled         =   "True"
      maxlength       =   "0"
      inputstyle      =   "7"
      passwordchar    =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captionwidth    =   "1300"
      caption         =   "MAC Address : "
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
Attribute VB_Name = "frmVersionLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const CN_CHECK_BOX = 0
Private Const CN_MAC_ADDRESS& = 1
Private Const CN_IP_ADDRESS& = 2
Private Const CN_APP_CODE& = 3
Private Const CN_APP_VERSION& = 4
Private Const CN_USER_NAME& = 5
Private Const CN_CREATE_DATETIME& = 6
Private Const CN_LOG_ID& = 7
Private Const CN_COL_COUNT& = 8

Private mLock As clsLockUI
Private m_arr As CgrdArray
Private WithEvents m_grd As CGridEX
Attribute m_grd.VB_VarHelpID = -1
Private m_sMode As String
Private Const MODULE_NAME As String = "frmVersionLog"
Public OrgCode As String
Private Sub chkSelectAll_Click()
On Error GoTo ErrHandle
Dim i As Long, s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkSelectAll.Value Then
      s = "-1"
   Else
      s = "0"
   End If
   For i = 1 To m_arr.ItemCount
      m_arr(i, CN_CHECK_BOX) = s
   Next i
   m_grd.Rebind
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkSelectAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim ErrMsg As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   If Not SEC_DelVersionLog(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SEC_DelVersionLog(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim Row As Long
Dim n As Long, i As Long

   n = 0
   For i = 1 To m_arr.ItemCount
      If val(m_arr(i, CN_CHECK_BOX)) <> 0 Then
         If Not SASC_AddValue("LOG_ID", m_arr(i, CN_LOG_ID), ErrMsg, n) Then Exit Function
         n = n + 1
      End If
   Next i
   If n = 0 Then
      ErrMsg = "โปรดระบุข้อมูลที่ต้องการลบ"
      Exit Function
   End If
   If MsgBox("ต้องการลบข้อมูล Log ที่เลือกไว้หรือไม่?", vbInformation + vbYesNo) <> vbYes Then
      SEC_DelVersionLog = True
      Exit Function
   End If
   '===========================
   'Call service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("RECORD_COUNT", CStr(n), ErrMsg) Then Exit Function

   If Not SASC_CallService("SEC_DelVersionLog", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function

   '===========================
   'Refresh grid
   For i = m_arr.ItemCount To 1 Step -1
      If val(m_arr(i, CN_CHECK_BOX)) <> 0 Then
         m_arr.Remove i
      End If
   Next i
   m_grd.Rebind
   chkSelectAll.Value = False
   
   SEC_DelVersionLog = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_DelVersionLog")
   Err.Raise gErrhandler.LastErrNo, "SEC_DelVersionLog", gErrhandler.LastErrMsg
End Function




Private Function SEC_TransferVersionLog(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim Row As Long
Dim n As Long, i As Long

   n = 0
   For i = 1 To m_arr.ItemCount
      If val(m_arr(i, CN_CHECK_BOX)) <> 0 Then
         If Not SASC_AddValue("APP_CODE", m_arr(i, CN_APP_CODE), ErrMsg, n) Then Exit Function
         If Not SASC_AddValue("MAC_ADDRESS", m_arr(i, CN_MAC_ADDRESS), ErrMsg, n) Then Exit Function
         If Not SASC_AddValue("APP_VERSION", m_arr(i, CN_APP_VERSION), ErrMsg, n) Then Exit Function
         n = n + 1
      End If
   Next i
   
   If n = 0 Then
      ErrMsg = "โปรดระบุข้อมูลที่ต้องการนำเข้า"
      Exit Function
   End If
   '===========================
   'Call service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("ORG_CODE", OrgCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("RECORD_COUNT", CStr(n), ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_TransferVersionLog", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
  
   '===========================
   'Refresh grid
   For i = m_arr.ItemCount To 1 Step -1
      If val(m_arr(i, CN_CHECK_BOX)) <> 0 Then
         m_arr.Remove i
      End If
   Next i
   m_grd.Rebind
   chkSelectAll.Value = False
   
   SEC_TransferVersionLog = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_TransferVersionLog")
   Err.Raise gErrhandler.LastErrNo, "SEC_TransferVersionLog", gErrhandler.LastErrMsg
End Function










Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Unload Me
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdImport_Click()
On Error GoTo ErrHandle
Dim ErrMsg As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SEC_TransferVersionLog(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim ErrMsg As String, ctrl As Control
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SEC_LstVersionLog(ErrMsg, ctrl) Then
      ShowMsg ErrMsg, vbInformation
      If Not ctrl Is Nothing Then
         mLock.UnlockUI
         ctrl.SetFocus
      End If
   End If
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



Private Sub RefreshInfo()
On Error GoTo ErrHandle
Dim Row As Long
   Row = GridEX1.RowIndex(GridEX1.Row)
   If Row <= 0 Then
      txtDetail(0).Text = ""
      txtDetail(1).Text = ""
      txtDetail(2).Text = ""
      txtDetail(3).Text = ""
      txtDetail(4).Text = ""
      txtDetail(5).Text = ""
   Else
      txtDetail(0).Text = m_arr(Row, CN_MAC_ADDRESS)
      txtDetail(1).Text = m_arr(Row, CN_APP_CODE)
      txtDetail(2).Text = m_arr(Row, CN_APP_VERSION)
      txtDetail(3).Text = m_arr(Row, CN_USER_NAME&)
      txtDetail(4).Text = m_arr(Row, CN_IP_ADDRESS)
      txtDetail(5).Text = DateFormat(m_arr(Row, CN_CREATE_DATETIME), dfVarStrYYYYMMDD_ENG, dfVarStrDDMMYYYY_THA, True)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshInfo")
   Err.Raise gErrhandler.LastErrNo, "RefreshInfo", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
   Screen.MousePointer = vbDefault
   txtUserName.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   Err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me

   Call Init_Control
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub


Private Sub Init_Control()
On Error GoTo ErrHandle
   Dim col As JSColumn
   Dim i As Long
   Dim arr(0 To 3) As String

   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = True

   GridEX1.Columns.Clear
   Set col = GridEX1.Columns.Add("", jgexCheckBox, jgexEditCheckBox)
   col.Width = 500
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   
   Set col = GridEX1.Columns.Add("MAC Address", jgexText, jgexEditNone)
   col.Width = 2000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.Selectable = False
      
   Set col = GridEX1.Columns.Add("IP Address", jgexText, jgexEditNone)
   col.Width = 2000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.Selectable = False
      
   Set col = GridEX1.Columns.Add("รหัสระบบงาน", jgexText, jgexEditNone)
   col.Width = 2000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.Selectable = False
      
   Set col = GridEX1.Columns.Add("Version", jgexText, jgexEditNone)
   col.Width = 2000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.Selectable = False
   
   Set m_arr = New CgrdArray
   m_arr.Init CN_COL_COUNT
   Set m_grd = New CGridEX
   Call m_grd.InitObject(GridEX1, m_arr, , False)
   Theme_SetGrid m_grd

   m_grd.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Control")
   Err.Raise gErrhandler.LastErrNo, "Init_Control", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Terminate()
On Error GoTo ErrHandle
   Set m_arr = Nothing
   Set m_grd = Nothing
   Set mLock = Nothing
   Set frmVersionLog = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Form_Terminate", gErrhandler.LastErrMsg
End Sub


Private Function SEC_LstVersionLog(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
Dim UserName As String, AppCode As String, MacAddress As String
Dim i As Long, n As Long
Dim arr(0 To CN_COL_COUNT - 1) As String
Dim v As Variant
   'Validate parameter
   If Not Validate_Range(txtUserName.Text, 0, SIZE_USER_NAME, "User Name", ErrMsg) Then Exit Function
   UserName = Trim$(txtUserName.Text)
   
   If Validate_Range(usrAppCode.RawCode, 0, SIZE_APP_CODE, "รหัสระบบงาน", ErrMsg) Then
      If Len(usrAppCode.RawCode) > 0 Then
         If Not usrAppCode.GetApp(ErrMsg) Then
            ErrMsg = Format_MSG(MSG_SEC_ERR_0035, "รหัสระบบงาน")
            Set ctrl = usrAppCode
            Exit Function
         End If
         AppCode = usrAppCode.APP_CODE
      Else
         AppCode = ""
      End If
   Else
      Set ctrl = usrAppCode
      Exit Function
   End If
   
      
   If Not Validate_Range(txtMac.Text, 0, SIZE_MAC_ADDRESS, "MAC Address", ErrMsg) Then Exit Function
   MacAddress = Trim$(txtMac.Text)
   If Len(UserName) = 0 And Len(AppCode) = 0 And Len(MacAddress) = 0 Then
      ErrMsg = "กรุณาระบุเงื่อนไขการค้นหาอย่างน้อย 1 อย่าง"
      Set ctrl = usrAppCode
      Exit Function
   End If

   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("CREATE_USER", UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("MAC_ADDRESS", MacAddress, ErrMsg) Then Exit Function

   If Not SASC_CallService("SEC_LstVersionLog", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   m_arr.Clear
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   If n = 0 Then
      m_grd.Rebind
      ErrMsg = "ไม่พบข้อมูล"
      Exit Function
   End If
   For i = 0 To n - 1
      arr(CN_CHECK_BOX) = "0"
      arr(CN_MAC_ADDRESS) = g_SASC.GetValue("MAC_ADDRESS", i)
      arr(CN_IP_ADDRESS) = g_SASC.GetValue("IP_ADDRESS", i)
      arr(CN_APP_CODE) = g_SASC.GetValue("APP_CODE", i)
      arr(CN_APP_VERSION) = g_SASC.GetValue("APP_VERSION", i)
      arr(CN_USER_NAME) = g_SASC.GetValue("CREATE_USER", i)
      arr(CN_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
      arr(CN_LOG_ID) = g_SASC.GetValue("LOG_ID", i)
      m_arr.Add arr
   Next i
   m_grd.Rebind
   chkSelectAll.Value = False

   SEC_LstVersionLog = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstVersionLog")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstVersionLog", gErrhandler.LastErrMsg
End Function



Private Sub GridEX1_BeforeUpdate(ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_BeforeUpdate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   RefreshInfo
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


