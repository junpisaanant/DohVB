VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS299 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   2100
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2100
   ScaleWidth      =   8400
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      BackColor       =   &H00E8EFE0&
      Caption         =   "ผู้ตรวจทาน"
      Height          =   1485
      Left            =   4230
      TabIndex        =   11
      Top             =   60
      Width           =   4095
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   2295
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   1005
         Width           =   375
      End
      Begin EMS.SmartTextBox txtVerifyPos 
         Height          =   315
         Left            =   1005
         TabIndex        =   5
         Top             =   645
         Width           =   2835
         _extentx        =   5001
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxvalue        =   0
         maxlength       =   100
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS299.frx":0000
      End
      Begin MSMask.MaskEdBox MskDate 
         Height          =   315
         Index           =   0
         Left            =   1005
         TabIndex        =   6
         Top             =   1005
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.ComboSelect cboVerifyName 
         Height          =   315
         Left            =   1005
         TabIndex        =   4
         Top             =   300
         Width           =   2925
         _extentx        =   5159
         _extenty        =   556
         font            =   "frmEMSS299.frx":002C
         rolename        =   "ผู้ตรวจทาน"
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ตรวจทาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   17
         Top             =   300
         Width           =   780
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   300
         TabIndex        =   16
         Top             =   645
         Width           =   600
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   585
         TabIndex        =   15
         Top             =   1005
         Width           =   315
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E8EFE0&
      Caption         =   "ผู้จัดทำ"
      Height          =   1485
      Left            =   30
      TabIndex        =   10
      Top             =   60
      Width           =   4095
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   2115
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1020
         Width           =   375
      End
      Begin EMS.SmartTextBox txtCreatePos 
         Height          =   315
         Left            =   825
         TabIndex        =   1
         Top             =   675
         Width           =   2835
         _extentx        =   5001
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxvalue        =   0
         maxlength       =   100
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS299.frx":0058
      End
      Begin MSMask.MaskEdBox MskDate 
         Height          =   315
         Index           =   1
         Left            =   825
         TabIndex        =   2
         Top             =   1035
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.ComboSelect cboCreateName 
         Height          =   315
         Left            =   825
         TabIndex        =   0
         Top             =   330
         Width           =   2925
         _extentx        =   5159
         _extenty        =   556
         font            =   "frmEMSS299.frx":0084
         rolename        =   "ผู้จัดทำ"
      End
      Begin VB.Label lblApprRole 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   240
         TabIndex        =   14
         Top             =   330
         Width           =   480
      End
      Begin VB.Label Label53 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   675
         Width           =   600
      End
      Begin VB.Label Label51 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   405
         TabIndex        =   12
         Top             =   1035
         Width           =   315
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5790
      TabIndex        =   8
      Top             =   1620
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7110
      TabIndex        =   9
      Top             =   1620
      Width           =   1230
   End
End
Attribute VB_Name = "frmEMSS299"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS299"
Private Const SCREEN_ID = "EMSS299"
Private Const TITLE_NAME = "ลงชื่อผู้จัดทำและชื่อผู้ตรวจทาน"

Private m_lMousePointer As Long
Private Cancel As Boolean
Private mBudgetYear As String
Private mRptMonth As String
Private mRptYear As String
Private mRentOrgId As String
Private mCreatename As String
Private mCreatePos As String
Private mCreateDate As String
Private mVerifyName As String
Private mVerifyPos As String
Private mVerifyDate As String


Public Property Get mCancel() As Boolean
   mCancel = Cancel
End Property

Public Property Let BUDGETYEAR(val As String)
   mBudgetYear = val
End Property

Public Property Let RptMonth(val As String)
   mRptMonth = val
End Property

Public Property Let RptYear(val As String)
   mRptYear = val
End Property

Public Property Let RentOrgId(val As String)
   mRentOrgId = val
End Property

Public Property Get CreateName() As String
   CreateName = mCreatename
End Property

Public Property Get CreatePos() As String
   CreatePos = mCreatePos
End Property

Public Property Get createDate() As String
   createDate = mCreateDate
End Property

Public Property Get VerifyName() As String
   VerifyName = mVerifyName
End Property

Public Property Get VerifyPos() As String
   VerifyPos = mVerifyPos
End Property

Public Property Get verifyDate() As String
   verifyDate = mVerifyDate
End Property

Private Sub cboCreateName_Change()
On Error GoTo ErrHandle

   txtCreatePos.Text = cboCreateName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCreateName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCreateName_Click()
On Error GoTo ErrHandle

   txtCreatePos.Text = cboCreateName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCreateName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboVerifyName_Change()
On Error GoTo ErrHandle

   txtVerifyPos.Text = cboVerifyName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboVerifyName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboVerifyName_Click()
On Error GoTo ErrHandle

   txtVerifyPos.Text = cboVerifyName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboVerifyName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ClickCalendar(mskDate(Index))
   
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

Private Sub cmdDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
  
   Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sDetail As String
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not E2_BeforePrintR215("2") Then GoTo BEFORE_EXIT
  
   Cancel = False
   Me.Hide
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False
Dim cls As clsValidateCboOfficer

Set cls = New clsValidateCboOfficer
   ValidateData = False
   If Trim$(cboCreateName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ผู้จัดทำ", "กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboCreateName.Enabled Then cboCreateName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtCreatePos.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้จัดทำ", "กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtCreatePos.Enabled Then txtCreatePos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, True, , "วันที่จัดทำ") Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboVerifyName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ผู้ตรวจทาน", "กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboVerifyName.Enabled Then cboVerifyName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtVerifyPos.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ตรวจทาน", "กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtVerifyPos.Enabled Then txtVerifyPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, True, , "วันที่ผู้ตรวจทาน") Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call cls.AddCombo(cboCreateName)
   Call cls.AddCombo(cboVerifyName)
   
   If Not cls.Validate Then GoTo BEFORE_EXIT


ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "VAlidateData")
   Err.Raise gErrhandler.LastErrNo, "VAlidateData", gErrhandler.LastErrMsg
End Function

Private Function E2_BeforePrintR215(SERVICE_OPTION As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim createDate As String
Dim verifyDate As String

   E2_BeforePrintR215 = False
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   mCreatename = Trim$(cboCreateName.Text)
   mCreatePos = Trim$(txtCreatePos.Text)
   mCreateDate = mskDate(1).Text
   
   mVerifyDate = mskDate(0).Text
   mVerifyName = Trim$(cboVerifyName.Text)
   mVerifyPos = Trim$(txtVerifyPos.Text)
   
   If Not SASDAddVar(gSASc, pSASD, "SIGN_CREATE_NAME", mCreatename) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_CREATE_POS", mCreatePos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_CREATE_DATE", DateDMY2YMD(mCreateDate)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "SIGN_VERIFY_NAME", mVerifyName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_VERIFY_POS", mVerifyPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_VERIFY_DATE", DateDMY2YMD(mVerifyDate)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RPT_MONTH", mRptMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RPT_YEAR", mRptYear) Then GoTo BEFORE_EXIT
   
   
   If Not CallService(gSASc, "E2_BeforePrintR215", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

   cboCreateName.Text = gSASc.SASDGetValue(rcode, "SIGN_CREATE_NAME")
   txtCreatePos.Text = gSASc.SASDGetValue(rcode, "SIGN_CREATE_POS")
   createDate = gSASc.SASDGetValue(rcode, "SIGN_CREATE_DATE")
   If createDate <> "" Then
      mskDate(1).Text = BCDate(UserDate(createDate, True))
   End If
   
   cboVerifyName.Text = gSASc.SASDGetValue(rcode, "SIGN_VERIFY_NAME")
   txtVerifyPos.Text = gSASc.SASDGetValue(rcode, "SIGN_VERIFY_POS")
   verifyDate = gSASc.SASDGetValue(rcode, "SIGN_VERIFY_DATE")
   If verifyDate <> "" Then
      mskDate(0).Text = BCDate(UserDate(verifyDate, True))
   End If
   
E2_BeforePrintR215 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "E2_BeforePrintR215")
   Err.Raise gErrhandler.LastErrNo, "E2_BeforePrintR215", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
 Set mLock = New clsLockUI
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
      
   cboCreateName.Clone = gCboOfficer
   cboCreateName.LockLevel = cbsOffice
   cboVerifyName.Clone = gCboOfficer
   cboVerifyName.LockLevel = cbsOffice
   

   Cancel = True
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   Call E2_BeforePrintR215("1")
   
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
