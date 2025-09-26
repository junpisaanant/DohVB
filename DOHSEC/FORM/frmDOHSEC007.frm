VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmDOHSEC007 
   BorderStyle     =   0  'None
   Caption         =   "อนุมัติการใช้งานเครื่องลูกข่าย"
   ClientHeight    =   9375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14460
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9375
   ScaleWidth      =   14460
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkAllItem 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกทั้งหมด"
      Height          =   225
      Left            =   435
      TabIndex        =   13
      Top             =   2760
      Width           =   2025
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   390
      Left            =   405
      TabIndex        =   20
      Top             =   7695
      Width           =   11070
      Begin VB.CommandButton cmdDelete 
         Appearance      =   0  'Flat
         Caption         =   "ลบ"
         Height          =   360
         Left            =   2640
         MaskColor       =   &H80000012&
         TabIndex        =   17
         Tag             =   "0"
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "ไม่อนุมัติ"
         Height          =   360
         Index           =   2
         Left            =   1320
         MaskColor       =   &H80000012&
         TabIndex        =   16
         Tag             =   "0"
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "หน้าหลัก"
         Height          =   360
         HelpContextID   =   1
         Index           =   3
         Left            =   9840
         MaskColor       =   &H80000012&
         TabIndex        =   18
         Top             =   30
         WhatsThisHelpID =   1
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "อนุมัติ"
         Height          =   360
         Index           =   1
         Left            =   30
         MaskColor       =   &H80000012&
         TabIndex        =   15
         Tag             =   "0"
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
   End
   Begin SmartUI.SUIFrame SUIFrame1 
      Height          =   2310
      Left            =   405
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   360
      Width           =   11025
      _ExtentX        =   19447
      _ExtentY        =   4075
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
      Begin VB.CommandButton cmdClear 
         Appearance      =   0  'Flat
         Caption         =   "ล้างเงื่อนไข"
         Height          =   360
         Left            =   9750
         MaskColor       =   &H80000012&
         TabIndex        =   12
         Top             =   840
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.ComboBox cboProvice 
         Height          =   315
         ItemData        =   "frmDOHSEC007.frx":0000
         Left            =   6120
         List            =   "frmDOHSEC007.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   840
         Width           =   2250
      End
      Begin VB.ComboBox cboRegion 
         Height          =   315
         ItemData        =   "frmDOHSEC007.frx":0004
         Left            =   1770
         List            =   "frmDOHSEC007.frx":0006
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   840
         Width           =   2250
      End
      Begin VB.CommandButton cmdDate 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   7320
         TabIndex        =   8
         Top             =   1650
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   9345
         TabIndex        =   10
         Top             =   1650
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Appearance      =   0  'Flat
         Caption         =   "ค้นหา"
         Height          =   360
         Left            =   9750
         MaskColor       =   &H80000012&
         TabIndex        =   11
         Top             =   360
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin SmartUI.SUITextCtrl txtComputerName 
         Height          =   345
         Left            =   4590
         TabIndex        =   5
         Top             =   1230
         Width           =   3675
         _ExtentX        =   6482
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "50"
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
         captionwidth    =   "1500"
         caption         =   "Computer Name : "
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
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         ItemData        =   "frmDOHSEC007.frx":0008
         Left            =   1770
         List            =   "frmDOHSEC007.frx":0015
         TabIndex        =   6
         Top             =   1650
         Width           =   2145
      End
      Begin SmartUI.SUITextCtrl txtMacAddress 
         Height          =   345
         Left            =   420
         TabIndex        =   4
         Top             =   1230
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
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin DOHSEC.ucrLookupOrg usrOrg 
         Height          =   375
         Index           =   0
         Left            =   420
         TabIndex        =   0
         Top             =   360
         Width           =   4695
         _ExtentX        =   8281
         _ExtentY        =   661
         clr_bk          =   16777215
         clr_cap         =   0
         caption         =   "หน่วยงาน : "
      End
      Begin DOHSEC.ucrLookupOrg usrOrg 
         Height          =   375
         Index           =   1
         Left            =   4740
         TabIndex        =   1
         Top             =   360
         Width           =   4695
         _ExtentX        =   8281
         _ExtentY        =   661
         clr_bk          =   16777215
         caption         =   "ถึง :"
      End
      Begin MSMask.MaskEdBox txtStartDate 
         Height          =   315
         Left            =   6120
         TabIndex        =   7
         Top             =   1650
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtEndDate 
         Height          =   315
         Left            =   8130
         TabIndex        =   9
         Top             =   1650
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เข้าใช้งานล่าสุด : "
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   4560
         TabIndex        =   25
         Top             =   1710
         Width           =   1515
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   7905
         TabIndex        =   24
         Top             =   1710
         Width           =   180
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ภาค : "
         Height          =   195
         Left            =   1305
         TabIndex        =   23
         Top             =   900
         Width           =   420
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จังหวัด : "
         Height          =   195
         Index           =   0
         Left            =   5475
         TabIndex        =   22
         Top             =   900
         Width           =   600
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ : "
         Height          =   195
         Left            =   1125
         TabIndex        =   21
         Top             =   1710
         Width           =   600
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4485
      Left            =   405
      TabIndex        =   14
      Top             =   3060
      Width           =   11040
      _ExtentX        =   19473
      _ExtentY        =   7911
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
      Column(1)       =   "frmDOHSEC007.frx":0039
      Column(2)       =   "frmDOHSEC007.frx":0101
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDOHSEC007.frx":01A5
      FormatStyle(2)  =   "frmDOHSEC007.frx":0261
      FormatStyle(3)  =   "frmDOHSEC007.frx":03BD
      FormatStyle(4)  =   "frmDOHSEC007.frx":046D
      FormatStyle(5)  =   "frmDOHSEC007.frx":0521
      FormatStyle(6)  =   "frmDOHSEC007.frx":05F9
      ImageCount      =   0
      PrinterProperties=   "frmDOHSEC007.frx":06B1
   End
End
Attribute VB_Name = "frmDOHSEC007"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME$ = "frmDOHSEC007"
Private Const OBJECT_CODE$ = "SECS007"
Private Const CN_COL_COUNT = 14
'VISIBLE
Private Const CN_CHECK = 0
Private Const CN_MAC_ADDRESS = 1
Private Const CN_COMPUTER_NAME = 2
Private Const CN_ORG = 3
Private Const CN_STATUS = 4
Private Const CN_APPROVE_USER = 5
Private Const CN_LAST_ACCESS_DATETIME = 6
Private Const CN_REMARK = 7
'INVISIBLE
Private Const CN_CLIENT_ID = 8
Private Const CN_APPROVE_DATETIME = 9
Private Const CN_CREATE_USER = 10
Private Const CN_CREATE_DATETIME = 11
Private Const CN_UPDATE_USER = 12
Private Const CN_UPDATE_DATETIME = 13
Private Const MSG_TITLE_QUESTION = "ยืนยัน"
Private mLock As clsLockUI
Private m_arr As CgrdArray
Private WithEvents m_grd As CGridEX
Attribute m_grd.VB_VarHelpID = -1
Private m_sMode As String
Public PrvID As String
Public OrgPortion As String
Private Const CN_WAIT = "รออนุมัติ"
Private Const CN_APPROVE = "อนุมัติ"
Private Const CN_NONAPPROVE = "ไม่อนุมัติ"
Private Const CN_WAIT_NO = "0"
Private Const CN_APPROVE_NO = "1"
Private Const CN_NONAPPROVE_NO = "2"
Public Property Get ObjCode()
   On Error GoTo ErrHandle
      ObjCode = OBJECT_CODE
BEFORE_EXIT:
      Exit Property
ErrHandle:
      Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
      Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property

Private Sub Init_Control()
On Error GoTo ErrHandle
   Dim col As JSColumn
   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = True

   GridEX1.Columns.Clear
   Set col = GridEX1.Columns.Add(" เลือก", jgexCheckBox, jgexEditCheckBox)
   col.Width = 880
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.EditType = jgexEditCheckBox

   Set col = GridEX1.Columns.Add(" MAC Address ", jgexText, jgexEditTextBox)
   col.Width = 1600
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   col.EditType = jgexEditNone

   Set col = GridEX1.Columns.Add(" Computer Name ", jgexText, jgexEditTextBox)
   col.Width = 1800
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   col.EditType = jgexEditNone
   
   Set col = GridEX1.Columns.Add(" หน่วยงาน ", jgexText, jgexEditTextBox)
   col.Width = 2400
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   col.EditType = jgexEditNone
   
   Set col = GridEX1.Columns.Add("สถานะ ", jgexText, jgexEditTextBox)
   col.Width = 800
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.EditType = jgexEditNone
   
   Set col = GridEX1.Columns.Add("ผู้อนุมัติ", jgexText, jgexEditTextBox)
   col.Width = 1400
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.EditType = jgexEditNone
   Set col = GridEX1.Columns.Add("วันที่เข้าใช้ล่าสุด", jgexText, jgexEditTextBox)
   col.Width = 1500
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.EditType = jgexEditNone
   
   Set col = GridEX1.Columns.Add("หมายเหตุ", jgexText, jgexEditTextBox)
   col.Width = 1500
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.EditType = jgexEditNone
   'INVISIBALE COLUMN
   Set col = GridEX1.Columns.Add("CLIENT_ID", jgexText, jgexEditTextBox)
   col.Width = 0
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.Visible = False
   col.EditType = jgexEditNone
   Set col = GridEX1.Columns.Add("APPROVE_DATETIME", jgexText, jgexEditTextBox)
   col.Width = 0
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.Visible = False
   col.EditType = jgexEditNone
   Set col = GridEX1.Columns.Add("CREATE_USER", jgexText, jgexEditTextBox)
   col.Width = 0
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.Visible = False
   col.EditType = jgexEditNone
   Set col = GridEX1.Columns.Add("CREATE_DATETIME", jgexText, jgexEditTextBox)
   col.Width = 0
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.Visible = False
   col.EditType = jgexEditNone
   Set col = GridEX1.Columns.Add("UPDATE_USER", jgexText, jgexEditTextBox)
   col.Width = 0
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.Visible = False
   col.EditType = jgexEditNone
   Set col = GridEX1.Columns.Add("UPDATE_DATETIME", jgexText, jgexEditTextBox)
   col.Width = 0
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.Visible = False
   col.EditType = jgexEditNone
   
   Set m_arr = New CgrdArray
   m_arr.Init CN_COL_COUNT
   Set m_grd = New CGridEX
   Call m_grd.InitObject(GridEX1, m_arr, , True)
   Theme_SetGrid m_grd

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Control")
   Err.Raise gErrhandler.LastErrNo, "Init_Control", gErrhandler.LastErrMsg
End Sub

Private Sub chkAllItem_Click()
   Dim n As Integer
   Dim i As Integer
   n = GridEX1.RowCount
      If chkAllItem.Value = 1 Then
         For i = 0 To n - 1
            m_arr.data(GridEX1.RowIndex(i + 1), CN_CHECK) = -1
         Next i
      Else
         For i = 0 To n - 1
            m_arr.data(GridEX1.RowIndex(i + 1), CN_CHECK) = 0
         Next i
      End If
   m_grd.Rebind
End Sub

Private Sub cmdClear_Click()
   mLock.UnlockUI
   usrOrg(0).Clear
   usrOrg(1).Clear
   cboStatus.Text = ""
   cboProvice.ListIndex = -1
   cboRegion.ListIndex = -1
   txtMacAddress.Text = ""
   txtComputerName.Text = ""
   txtStartDate.Text = Replace(txtStartDate.Mask, "#", "_")
   txtEndDate.Text = Replace(txtEndDate.Mask, "#", "_")
   m_grd.DataClear
End Sub

Private Sub cmdDate_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0
         LK_SelectCalendar True, Me, txtStartDate
         
      Case 1
         LK_SelectCalendar True, Me, txtEndDate
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ChkSelectGrid() As Boolean
   Dim check As String
   Dim i As Integer
   ChkSelectGrid = False
   If m_arr.ItemCount >= 1 Then
      For i = 1 To m_arr.ItemCount
         check = Trim$(m_arr.data(i, CN_CHECK))
         If check <> "" Then
            ChkSelectGrid = True
         End If
      Next i
   End If
End Function

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim ErrMsg As String
Dim check As String
Dim i As Integer
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If ChkSelectGrid Then

   Else
      ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0038, ""), vbInformation
      GoTo BEFORE_EXIT
   End If
            
   If MsgBox(GetMsg(Delete_Data_Confirm, "อนุมัติการใช้งานเครื่องลูกข่าย"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   If m_arr.ItemCount >= 1 Then
      For i = 1 To m_arr.ItemCount
       check = Trim$(m_arr.data(i, CN_CHECK))
         If check <> "" Then
'            If Trim(m_arr.data(i, CN_STATUS)) = CN_APPROVE Then
'               Call MsgBox(GetMsg(Delete_Data_Fail, "สถานะเครื่องลูกข่ายเป็นอนุมัติ"))
'               GoTo BEFORE_EXIT
'            End If
         End If
      Next i
   End If

   If Not Delete_ToDB Then GoTo BEFORE_EXIT
   If Not LoadData(ErrMsg) Then
         ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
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

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
   Delete_ToDB = False
   
   Dim ErrMsg As String
   Dim sClientID As String
   Dim mServiceName As String
   Dim rec As Integer
   Dim i As Integer

   sClientID = m_arr.data(GridEX1.Row, CN_CLIENT_ID)
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   
   rec = 0
   For i = 0 To GridEX1.ItemCount - 1
      If val(m_arr.data(GridEX1.RowIndex(i + 1), CN_CHECK)) <> 0 Then
        If Not SASC_AddValue("CLIENT_ID", m_arr(i + 1, CN_CLIENT_ID), ErrMsg, rec) Then Exit Function
        rec = rec + 1
      End If
   Next i
   If Not SASC_AddValue("RECORD_COUNT", Trim(rec & ""), ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_DelClientRegister", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      Exit Function
   End If
   
   Delete_ToDB = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub cmdMain_Click(Index As Integer)
   On Error GoTo ErrHandle
   Dim ErrMsg As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

      Select Case Index
         Case 1
            If ChkSelectGrid Then
               If Not UpdateApproveStatus(Index) Then
               End If
            Else
               ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0038, ""), vbInformation
            End If
         Case 2
            If ChkSelectGrid Then
               If Not UpdateApproveStatus(Index) Then
               End If
            Else
               ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0038, ""), vbInformation
            End If
         Case 3
            Unload Me
            Exit Sub
      End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMain_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function UpdateApproveStatus(ByVal Index As Integer) As Boolean
   On Error GoTo ErrHandle
   'ใช้ IndexKey เป็นตัวระบุบสถานะ Status
   Dim n As Integer
   Dim i As Integer
   Dim ErrMsg As String
   UpdateApproveStatus = False
   n = GridEX1.RowCount
   If n > 0 Then
      
      Dim rec As Integer
      rec = 0
      For i = 0 To n - 1
         If val(m_arr.data(GridEX1.RowIndex(i + 1), CN_CHECK)) <> 0 Then
           If Not SASC_AddValue("CLIENT_ID", m_arr(i + 1, CN_CLIENT_ID), ErrMsg, rec) Then Exit Function
           rec = rec + 1
         End If
      Next i
      
      If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
      If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
      If Not SASC_AddValue("RECORD_COUNT", Trim(rec & ""), ErrMsg) Then Exit Function
      If Not SASC_AddValue("STATUS", Trim(Index & ""), ErrMsg) Then Exit Function
      If Not SASC_CallService("SEC_UpdClientRegister", ErrMsg, g_lTOTrans) Then
         ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
      If Not SASC_RetOK(ErrMsg) Then
         If Not LoadData(ErrMsg) Then
            ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
         End If
         chkAllItem.Value = 0
      End If
      UpdateApproveStatus = True
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "UpdateApproveStatus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   
End Function

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim ErrMsg As String
   Dim TimeOut As String
   
   If usrOrg(0).Text <> "___-__" Then
      If Not SASC_AddValue("FROM_ORG_CODE", Replace(usrOrg(0).Text, "-", ""), ErrMsg) Then Exit Sub
   End If
   
   If usrOrg(1).Text <> "___-__" Then
      If Not SASC_AddValue("TO_ORG_CODE", Replace(usrOrg(1).Text, "-", ""), ErrMsg) Then Exit Sub
   End If
   
   If cboProvice.ListIndex <> -1 Then
      If Not SASC_AddValue("PRV_ID", g_LkProvince.ValueEx(cboProvice.ItemData(cboProvice.ListIndex), "PRV_ID"), ErrMsg) Then Exit Sub
   End If
   
   If cboRegion.ListIndex <> -1 And cboRegion.Text <> "" Then
      If Not SASC_AddValue("ORG_PORTION", g_LkRegion.ValueEx(cboRegion.ItemData(cboRegion.ListIndex), "REGION_CODE"), ErrMsg) Then Exit Sub
   End If
   
   If Not SASC_AddValue("MAC_ADDRESS", txtMacAddress.Text, ErrMsg) Then Exit Sub
   If Not SASC_AddValue("COMPUTER_NAME", txtComputerName.Text, ErrMsg) Then Exit Sub
   
   If (txtStartDate.Text <> txtStartDate.Mask) And (txtStartDate.Text <> "__/__/____") Then
      If Not Validate_DateEX(txtStartDate.Text, False, , "วันที่เข้าใช้งานล่าสุด") Then
         mLock.UnlockUI
'         ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0038, ""), vbInformation
         txtStartDate.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not SASC_AddValue("LAST_ACCESS_FROM", DateDMY2YMDP(Trim$(txtStartDate.Text)), ErrMsg) Then Exit Sub
   End If
   If (txtEndDate.Text <> txtEndDate.Mask) And (txtEndDate.Text <> "__/__/____") Then
      If Not Validate_DateEX(txtEndDate.Text, False, , "วันที่เข้าใช้งานล่าสุด ถึง") Then
         mLock.UnlockUI
         txtEndDate.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not SASC_AddValue("LAST_ACCESS_TO", DateDMY2YMDP(Trim$(txtEndDate.Text)), ErrMsg) Then Exit Sub
   End If
   
   If cboStatus.Text <> "" And cboStatus.ListIndex <> -1 Then
      If Not SASC_AddValue("STATUS", cboStatus.ListIndex, ErrMsg) Then Exit Sub
   End If
   
   If Not LoadData(ErrMsg) Then
         ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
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

Private Sub cboRegion_Click()
On Error GoTo ErrHandle
   Dim code As String
   Dim i As Long
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If cboRegion.ListIndex < 0 Then
      cboProvice.Clear
   Else
      code = g_LkRegion.ValueEx(cboRegion.ItemData(cboRegion.ListIndex), "REGION_CODE")
      cboProvice.Clear
      For i = 0 To g_LkProvince.Count - 1
         If g_LkProvince.ValueEx(i, "REGION_CODE") = code And g_LkProvince.ValueEx(i, "STATUS") = CODE_STATUS_E Then
            cboProvice.AddItem g_LkProvince.ValueEx(i, "PRV_NAME")
            cboProvice.ItemData(cboProvice.NewIndex) = i
            If g_LkProvince.ValueEx(i, "PRV_ID") = PrvID Then
               cboProvice.ListIndex = cboProvice.NewIndex
            End If
         End If
         cboProvice.ListIndex = -1
      Next i
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRegion_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Dim s As String
   Dim i As Integer
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   Call Init_Control
'   If Not LoadData(s) Then
'      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
'   End If
   
   If Not g_LkProvince.QueryData Then
      ShowMsg g_LkProvince.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If

   If Not g_LkRegion.QueryData Then
      ShowMsg g_LkRegion.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   cboRegion.Clear
   For i = 0 To g_LkRegion.Count - 1
      If g_LkRegion.ValueEx(i, "STATUS") = CODE_STATUS_E Then
         cboRegion.AddItem g_LkRegion.ValueEx(i, "REGION_NAME")
         cboRegion.ItemData(cboRegion.NewIndex) = i
         If g_LkRegion.ValueEx(i, "REGION_CODE") = OrgPortion Then
            cboRegion.ListIndex = cboRegion.NewIndex
         End If
      End If
   Next i
   
   cboProvice.Clear
   If Len(OrgPortion) > 0 Then
      For i = 0 To g_LkProvince.Count - 1
         If g_LkProvince.ValueEx(i, "REGION_CODE") = OrgPortion _
            And g_LkProvince.ValueEx(i, "STATUS") = CODE_STATUS_E Then
            cboProvice.AddItem g_LkProvince.ValueEx(i, "PRV_NAME")
            cboProvice.ItemData(cboProvice.NewIndex) = i
            If g_LkProvince.ValueEx(i, "PRV_ID") = PrvID Then
               cboProvice.ListIndex = cboProvice.NewIndex
            End If
         End If
      Next i
   End If
   m_grd.DataClear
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
   Set mLock = Nothing
   RestoreStatus
   Set frmDOHSEC007 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Public Function LK_SelectCalendar(ByVal AllowClear As Boolean, ByVal Parent As Form, ByRef MskEdBox As MaskEdBox) As Boolean
   On Error GoTo ErrHandle
   Dim frm As frmCalendar
   Dim ret As Boolean
   Dim dRet As Boolean
   Dim s As String
   s = DateFormat(MskEdBox.Text, dfVarStrDDMMYYYY_THA, dfVarStrYYYYMMDD_ENG, False, dRet)
   Set frm = New frmCalendar
   If dRet Then
      frm.OldDate = s
   End If
   frm.Show vbModal, Parent
   If frm.Calendar1.selectDate = "CR" Then
      If AllowClear Then MskEdBox.Text = "__/__/____"
      ret = IIf(AllowClear, True, False)
   ElseIf Len(frm.Calendar1.selectDate) > 0 Then
      MskEdBox.Text = DateFormat(frm.Calendar1.selectDate, dfVarStrYYYYMMDD_ENG, dfVarStrDDMMYYYY_THA)
      ret = True
   Else
      ret = False
   End If
   Unload frm
   LK_SelectCalendar = ret
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   If Not frm Is Nothing Then
      Unload frm
   End If
   Call gErrhandler.LogError(MODULE_NAME, "LK_SelectCalendar")
   Err.Raise gErrhandler.LastErrNo, "LK_SelectCalendar", gErrhandler.LastErrMsg
End Function

Private Function LoadData(ByRef ErrMsg As String) As Boolean
   On Error GoTo ErrHandle
   Dim n As Long, i As Long, Row As Long
   Dim arr(0 To CN_COL_COUNT - 1)
   
   LoadData = False
      If usrOrg(0).Text <> "___-__" Then
      If Not SASC_AddValue("FROM_ORG_CODE", Replace(usrOrg(0).Text, "-", ""), ErrMsg) Then Exit Function
   End If
   
   If usrOrg(1).Text <> "___-__" Then
      If Not SASC_AddValue("TO_ORG_CODE", Replace(usrOrg(1).Text, "-", ""), ErrMsg) Then Exit Function
   End If
   
   If cboProvice.ListIndex <> -1 Then
      If Not SASC_AddValue("PRV_ID", g_LkProvince.ValueEx(cboProvice.ItemData(cboProvice.ListIndex), "PRV_ID"), ErrMsg) Then Exit Function
   End If
   
   If cboRegion.ListIndex <> -1 And cboRegion.Text <> "" Then
      If Not SASC_AddValue("ORG_PORTION", g_LkRegion.ValueEx(cboRegion.ItemData(cboRegion.ListIndex), "REGION_CODE"), ErrMsg) Then Exit Function
   End If
   
   If Not SASC_AddValue("MAC_ADDRESS", txtMacAddress.Text, ErrMsg) Then Exit Function
   If Not SASC_AddValue("COMPUTER_NAME", txtComputerName.Text, ErrMsg) Then Exit Function
   
   If (txtStartDate.Text <> txtStartDate.Mask) And (txtStartDate.Text <> "__/__/____") Then
      If Not Validate_DateEX(txtStartDate.Text, False, , "วันที่เข้าใช้งานล่าสุด") Then
         mLock.UnlockUI
'         ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0038, ""), vbInformation
         txtStartDate.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not SASC_AddValue("LAST_ACCESS_FROM", DateDMY2YMDP(Trim$(txtStartDate.Text)), ErrMsg) Then Exit Function
   End If
   If (txtEndDate.Text <> txtEndDate.Mask) And (txtEndDate.Text <> "__/__/____") Then
      If Not Validate_DateEX(txtEndDate.Text, False, , "วันที่เข้าใช้งานล่าสุด ถึง") Then
         mLock.UnlockUI
         txtEndDate.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not SASC_AddValue("LAST_ACCESS_TO", DateDMY2YMDP(Trim$(txtEndDate.Text)), ErrMsg) Then Exit Function
   End If
   
   If cboStatus.Text <> "" And cboStatus.ListIndex <> -1 Then
      If Not SASC_AddValue("STATUS", cboStatus.ListIndex, ErrMsg) Then Exit Function
   End If
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("ORDER_BY", "2", ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstClientRegister", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   If n <= 0 Then
      m_arr.Clear
      m_grd.Rebind
      ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0036, ""), vbInformation
      LoadData = True
      Exit Function
   End If
   m_arr.Clear
   For i = 0 To n - 1
      arr(CN_CLIENT_ID) = g_SASC.GetValue("CLIENT_ID", i)
      arr(CN_MAC_ADDRESS) = g_SASC.GetValue("MAC_ADDRESS", i)
      arr(CN_COMPUTER_NAME) = g_SASC.GetValue("COMPUTER_NAME", i)
      arr(CN_ORG) = Format_OrgAddress(g_SASC.GetValue("ORG_FULLCODE", i)) & " : " & g_SASC.GetValue("ORG_NAME", i)
      arr(CN_REMARK) = g_SASC.GetValue("REMARK", i)
      
      If StrComp(g_SASC.GetValue("STATUS", i), CN_WAIT_NO) = 0 Then
         arr(CN_STATUS) = CN_WAIT
      ElseIf StrComp(g_SASC.GetValue("STATUS", i), CN_APPROVE_NO) = 0 Then
         arr(CN_STATUS) = CN_APPROVE
      ElseIf StrComp(g_SASC.GetValue("STATUS", i), CN_NONAPPROVE_NO) = 0 Then
         arr(CN_STATUS) = CN_NONAPPROVE
      Else
         'Another Case
         arr(CN_STATUS) = g_SASC.GetValue("STATUS", i)
      End If

      arr(CN_APPROVE_USER) = g_SASC.GetValue("APPROVE_USER", i)
      arr(CN_APPROVE_DATETIME) = g_SASC.GetValue("APPROVE_DATETIME", i)
      arr(CN_LAST_ACCESS_DATETIME) = DateYMD2DMY(g_SASC.GetValue("LAST_ACCESS_DATETIME", i), True, , False)
      arr(CN_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
      arr(CN_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
      arr(CN_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
      arr(CN_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
      m_arr.Add arr
   Next i
   
   m_grd.Rebind
   LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_LstCommonProp")
   Err.Raise gErrhandler.LastErrNo, "ORG_LstCommonProp", gErrhandler.LastErrMsg
End Function

