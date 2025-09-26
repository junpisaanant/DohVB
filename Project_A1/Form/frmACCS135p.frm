VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS135p 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลสำหรับแสดงรายงาน [ACCS135p]"
   ClientHeight    =   3525
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6090
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3525
   ScaleWidth      =   6090
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSelect 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   100
      TabIndex        =   9
      Top             =   3100
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   4660
      TabIndex        =   10
      Top             =   3100
      Width           =   1335
   End
   Begin VB.Frame fraHRptType3 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ข้อมูลส่วนหัวรายงาน"
      Height          =   2925
      Left            =   100
      TabIndex        =   11
      Top             =   100
      Width           =   5895
      Begin VB.CommandButton cmdReportCalen 
         Height          =   315
         Left            =   3645
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   600
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOwnerName 
         Height          =   315
         Left            =   2460
         TabIndex        =   0
         Top             =   240
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   100
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSMask.MaskEdBox mskReportDate 
         Height          =   315
         Left            =   2460
         TabIndex        =   1
         Top             =   600
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.ComboSelect cboReportName 
         Height          =   315
         Left            =   2460
         TabIndex        =   3
         Top             =   960
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtReportPosition 
         Height          =   315
         Left            =   2460
         TabIndex        =   4
         Top             =   1320
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   100
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtOrgnName 
         Height          =   315
         Left            =   2460
         TabIndex        =   5
         Top             =   1680
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   100
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtSubOrgnName 
         Height          =   315
         Left            =   2460
         TabIndex        =   6
         Top             =   2040
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   100
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtOrgnTelNo 
         Height          =   315
         Left            =   1500
         TabIndex        =   7
         Top             =   2415
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   100
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtOrgnFaxNo 
         Height          =   315
         Left            =   4050
         TabIndex        =   8
         Top             =   2415
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   100
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblOrgnFaxNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "โทรสาร"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3450
         TabIndex        =   12
         Top             =   2475
         Width           =   525
      End
      Begin VB.Label lblOrgnTelNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "โทรศัพท์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   810
         TabIndex        =   13
         Top             =   2475
         Width           =   615
      End
      Begin VB.Label lblSubOrgnName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ส่วน/กอง/สำนัก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1275
         TabIndex        =   14
         Top             =   2100
         Width           =   1110
      End
      Begin VB.Label lblOrgnName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1695
         TabIndex        =   15
         Top             =   1740
         Width           =   690
      End
      Begin VB.Label lblReportPosition 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1785
         TabIndex        =   16
         Top             =   1380
         Width           =   600
      End
      Begin VB.Label lblReportName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้รายงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1545
         TabIndex        =   17
         Top             =   1020
         Width           =   840
      End
      Begin VB.Label lblReportDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วัน/เดือน/ปี ที่รายงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   840
         TabIndex        =   18
         Top             =   660
         Width           =   1545
      End
      Begin VB.Label lblOwnerName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ส่วนราชการ/รัฐวิสาหกิจเจ้าสังกัด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   19
         Top             =   300
         Width           =   2265
      End
   End
End
Attribute VB_Name = "frmACCS135p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS135p"
Private Const SCREEN_ID = "ACCS135p"
Private Const TITLE_NAME = "ข้อมูลสำหรับแสดงรายงาน"

Private mFCCArray As CgrdArray
Private Enum COL
   C_FORM_TYPE_NAME = 0
   C_CONFIG_DESC
   C_CONFIG_VALUE
   C_FORM_TYPE
   C_CONFIG_NAME
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum

Private mBlnCancel As Boolean
Private mOwnerName As String
Private mReportDate As String
Private mReporterName As String
Private mReporterPosition As String
Private mReporterOrg As String
Private mReporterDiv As String
Private mReporterTel As String
Private mReporterFax As String

Public Property Get SelectCancel() As Boolean
   SelectCancel = mBlnCancel
End Property

Public Property Get OwnerName() As String
   OwnerName = mOwnerName
End Property

Public Property Get ReportDate() As String
   ReportDate = mReportDate
End Property

Public Property Get ReporterName() As String
   ReporterName = mReporterName
End Property

Public Property Get ReporterPosition() As String
   ReporterPosition = mReporterPosition
End Property

Public Property Get ReporterOrg() As String
   ReporterOrg = mReporterOrg
End Property

Public Property Get ReporterDiv() As String
   ReporterDiv = mReporterDiv
End Property

Public Property Get ReporterTel() As String
   ReporterTel = mReporterTel
End Property

Public Property Get ReporterFax() As String
   ReporterFax = mReporterFax
End Property

Private Sub cboReportName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtReportPosition.text = cboReportName.Text2
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReportName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReportName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtReportPosition.text = cboReportName.Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReportName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReportCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskReportDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskReportDate.Enabled Then mskReportDate.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReportCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateRptHeaderType3() Then
      GoTo BEFORE_EXIT
   End If

   Call SelectData
   mBlnCancel = False
   
   Call DoExit

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.tag = SCREEN_ID
   cmdReportCalen.Picture = LoadResPicture("CALENDAR", 0)
   
   Call InitForm_Style(Me, True, True)

   Set mFCCArray = New CgrdArray
   Call mFCCArray.init(COL.C_COUNT)
   
   cboReportName.Clone = gCboOfficer
   cboReportName.LockLevel = cbsOffice
   
   Call LoadFormConfigData
   Call DefaultHeaderReportType3
   
   mBlnCancel = True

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set frmACCS135p = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function LoadFormConfigData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData

   LoadFormConfigData = False

   mFCCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstFormConfig", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
      
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)

   Call cls.SetValue(COL.C_CONFIG_DESC, "CONFIG_DESC")
   Call cls.SetValue(COL.C_CONFIG_VALUE, "CONFIG_VALUE")
   Call cls.SetValue(COL.C_FORM_TYPE, "FORM_TYPE")
   Call cls.SetValue(COL.C_CONFIG_NAME, "CONFIG_NAME")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
     

   For i = 1 To Rowcount
      pData(COL.C_CONFIG_DESC) = cls.GetValue(COL.C_CONFIG_DESC)
      pData(COL.C_CONFIG_VALUE) = cls.GetValue(COL.C_CONFIG_VALUE)
      pData(COL.C_FORM_TYPE) = cls.GetValue(COL.C_FORM_TYPE)
      pData(COL.C_CONFIG_NAME) = cls.GetValue(COL.C_CONFIG_NAME)
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_CREATE_DATETIME))
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      pData(COL.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_UPDATE_DATETIME))
      
      Select Case pData(COL.C_FORM_TYPE)
         Case FORM_TYPE_01
            pData(COL.C_FORM_TYPE_NAME) = FORM_TYPE_01_NAME
         Case FORM_TYPE_02
            pData(COL.C_FORM_TYPE_NAME) = FORM_TYPE_02_NAME
      End Select
      
      mFCCArray.Add pData
   Next i
      
   LoadFormConfigData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadFormConfigData")
   Err.Raise gErrhandler.LastErrNo, "LoadFormConfigData", gErrhandler.LastErrMsg
End Function

Private Function GetFormConfigValue(ByVal pConfigName As String) As String
On Error GoTo ErrHandle

   GetFormConfigValue = ""
   If Not mFCCArray Is Nothing Then
      If mFCCArray.ItemCount > 0 Then
         GetFormConfigValue = mFCCArray.data(mFCCArray.FindPattern(COL.C_CONFIG_NAME, pConfigName), COL.C_CONFIG_VALUE)
      End If
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetFormConfigValue")
   Err.Raise gErrhandler.LastErrNo, "GetFormConfigValue", gErrhandler.LastErrMsg
End Function

Private Sub DefaultHeaderReportType3()
On Error GoTo ErrHandle

   txtOwnerName.text = GetFormConfigValue(FC_REPORT_OWNER_NAME)
   mskReportDate.text = ThaiDate((Left$(gCurrentDateTime, 10)))
   cboReportName.text = GetFormConfigValue(FC_REPORTER_NAME)
   txtReportPosition.text = GetFormConfigValue(FC_REPORTER_POS)
   txtOrgnName.text = GetFormConfigValue(FC_REPORTER_ORG)
   txtSubOrgnName.text = GetFormConfigValue(FC_REPORTER_DIV)
   txtOrgnTelNo.text = GetFormConfigValue(FC_REPORTER_TEL)
   txtOrgnFaxNo.text = GetFormConfigValue(FC_REPORTER_FAX)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultHeaderReportType3")
   Err.Raise gErrhandler.LastErrNo, "DefaultHeaderReportType3", gErrhandler.LastErrMsg
End Sub

Private Function ValidateRptHeaderType3() As Boolean
On Error GoTo ErrHandle
   ValidateRptHeaderType3 = False

   If Trim$(txtOwnerName.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOwnerName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOwnerName.Enabled Then txtOwnerName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskReportDate, lblReportDate.Caption, True) Then
      mLock.UnlockUI
      If mskReportDate.Enabled Then mskReportDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboReportName.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblReportName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboReportName.Enabled Then cboReportName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtReportPosition.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblReportPosition.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtReportPosition.Enabled Then txtReportPosition.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOrgnName.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrgnName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOrgnName.Enabled Then txtOrgnName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtSubOrgnName.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSubOrgnName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtSubOrgnName.Enabled Then txtSubOrgnName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOrgnTelNo.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrgnTelNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOrgnTelNo.Enabled Then txtOrgnTelNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOrgnFaxNo.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrgnFaxNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOrgnFaxNo.Enabled Then txtOrgnFaxNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateRptHeaderType3 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRptHeaderType3")
   Err.Raise gErrhandler.LastErrNo, "ValidateRptHeaderType3", gErrhandler.LastErrMsg
End Function

Private Sub SelectData()
On Error GoTo ErrHandle

   mOwnerName = txtOwnerName.text
   mReportDate = mskReportDate.text
   mReporterName = cboReportName.text
   mReporterPosition = txtReportPosition.text
   mReporterOrg = txtOrgnName.text
   mReporterDiv = txtSubOrgnName.text
   mReporterTel = txtOrgnTelNo.text
   mReporterFax = txtOrgnFaxNo.text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub
