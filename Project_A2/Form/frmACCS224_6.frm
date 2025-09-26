VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS224_6 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Form1"
   ClientHeight    =   1935
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7620
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1935
   ScaleWidth      =   7620
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboBank 
      Height          =   315
      Left            =   1020
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1110
      Width           =   3015
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   6330
      TabIndex        =   1
      Top             =   1470
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   5040
      TabIndex        =   0
      Top             =   1470
      Width           =   1215
   End
   Begin EMS.SmartTextBox txtCreditorName 
      Height          =   315
      Left            =   1020
      TabIndex        =   2
      Top             =   60
      Width           =   3375
      _ExtentX        =   5953
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   0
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
   Begin EMS.SmartTextBox txtCreditorAddr 
      Height          =   645
      Left            =   1020
      TabIndex        =   3
      Top             =   420
      Width           =   6525
      _ExtentX        =   11509
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   0
      MultiLine       =   -1  'True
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
   Begin MSMask.MaskEdBox mskBookNo 
      Height          =   315
      Left            =   5565
      TabIndex        =   5
      Top             =   1110
      Width           =   1980
      _ExtentX        =   3493
      _ExtentY        =   556
      _Version        =   393216
      Appearance      =   0
      PromptChar      =   "_"
   End
   Begin VB.Label lblBookNo 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลขที่บัญชีธนาคาร"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   4245
      TabIndex        =   9
      Top             =   1110
      Width           =   1260
   End
   Begin VB.Label lblBank 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ธนาคาร"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   420
      TabIndex        =   8
      Top             =   1110
      Width           =   555
   End
   Begin VB.Label lblCreditorName 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ชื่อผู้ประกัน"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   180
      TabIndex        =   7
      Top             =   60
      Width           =   795
   End
   Begin VB.Label lblCreditorAddr 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ที่อยู่ผู้ประกัน"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   75
      TabIndex        =   6
      Top             =   420
      Width           =   900
   End
End
Attribute VB_Name = "frmACCS224_6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS224_6"
Private Const SCREEN_ID = "ACCS224_6"
Private Const TITLE_NAME = "ข้อมูลผู้ประกัน"
Private mLock As ClsLockUI
Private mSave As Boolean
Private mCreditorId As String
Private mCreditorName As String
Private mCBank As CgrdArray

Public Property Let pCreditorName(val As String)
   mCreditorName = val
End Property

Public Property Get pSave() As Boolean
   pSave = mSave
End Property

Public Property Get pCreditorId() As String
   pCreditorId = mCreditorId
End Property

Public Property Get pCreditorName() As String
   pCreditorName = mCreditorName
End Property

Private Function LoadComboData() As Boolean
On Error GoTo ErrHandle

   LoadComboData = False

   LoadCboBank cboBank, mCBank

   LoadComboData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   err.Raise gErrhandler.LastErrNo, "LoadComboData", gErrhandler.LastErrMsg
End Function

Public Function GetAccountFormat(cbo As ComboBox, ByRef accountStyle As String, ByRef accountFormat As String) As Integer
On Error GoTo ErrHandle
   Dim i As Long
   Dim iBookBankNoMaxUnit As Integer
   iBookBankNoMaxUnit = 0

   If cboBank.listindex <= 0 Then GoTo BEFORE_EXIT
   If mCBank(cboBank.listindex + 1, COL_BANK.C_BOOK_BANK_NO_MAX_UNIT) <> "" Then
      iBookBankNoMaxUnit = CInt(mCBank(cboBank.listindex + 1, COL_BANK.C_BOOK_BANK_NO_MAX_UNIT))
   End If

   If iBookBankNoMaxUnit = 10 Then
      accountStyle = gConstAccount
      accountFormat = gConstAccountFormat
   ElseIf iBookBankNoMaxUnit = 12 Then
      accountStyle = gConstAccount_GSB
      accountFormat = gConstAccountFormat_GSB
   Else
      accountStyle = ""
      accountFormat = ""
   End If

   GetAccountFormat = iBookBankNoMaxUnit
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetAccountFormat")
   err.Raise gErrhandler.LastErrNo, "GetListIndexByText", gErrhandler.LastErrMsg
End Function

Private Sub cboBank_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   Dim sAccountStyle As String
   Dim sAccountFormat As String

   Call GetListIndexByText(cboBank)
   If cboBank.listindex < 0 Then GoTo BEFORE_EXIT
   Call GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
   mskBookNo.Mask = sAccountFormat
   mskBookNo.Text = sAccountStyle
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBank_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   Me.Hide
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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

   Dim iBookBankNoMaxUnit As Integer
   Dim sAccountStyle As String
   Dim sAccountFormat As String

   If Not AccValidate_Lengh(txtCreditorName.Text, lblCreditorName.Caption, 1, 100, True) Then
      mLock.UnlockUI
      If ChkSetFocus(txtCreditorName) Then txtCreditorName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtCreditorAddr.Text, lblCreditorAddr.Caption, 1, 250, True) Then
      mLock.UnlockUI
      If ChkSetFocus(txtCreditorAddr) Then txtCreditorAddr.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Len(Trim$(Unformat_BookBankNo(mskBookNo.Text))) <> 0 Or cboBank.listindex > 0 Then
      If cboBank.listindex <= 0 Then
         MsgBox GetMsg(Require_Data_Combo, lblBank.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If ChkSetFocus(cboBank) Then cboBank.SetFocus
         GoTo BEFORE_EXIT
      End If
   
      If Not AccValidate_Lengh(Trim$(Unformat_BookBankNo(mskBookNo.Text)), lblBookNo.Caption, 1, 20, True) Then
         mLock.UnlockUI
         If ChkSetFocus(mskBookNo) Then mskBookNo.SetFocus
         GoTo BEFORE_EXIT
      End If

      If cboBank.listindex > 0 Then
         iBookBankNoMaxUnit = GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
         If mskBookNo.Text = sAccountStyle Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblBookNo.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If ChkSetFocus(mskBookNo) Then mskBookNo.SetFocus
            GoTo BEFORE_EXIT
         Else
            If Len(Trim$(Unformat_BookBankNo(mskBookNo.Text))) <> iBookBankNoMaxUnit Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblBookNo.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If ChkSetFocus(mskBookNo) Then mskBookNo.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If

   If Not A2_InsCreditor Then GoTo BEFORE_EXIT
   mSave = True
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   mSave = False

   Call InitForm_Style(Me, frmSearch:=False)
   Call SetUI

   mskBookNo.Mask = gConstAccountFormat
   mskBookNo.Text = gConstAccount

   Call LoadComboData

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

Private Function A2_InsCreditor() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pdata() As String
   
   
   A2_InsCreditor = False
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsCreditor", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
  
  mCreditorId = SASDGetValue(gSaSc, rcode, "CREDITOR_ID")
  mCreditorName = Trim$(txtCreditorName.Text)
  
   A2_InsCreditor = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsCreditor")
   err.Raise gErrhandler.LastErrNo, "A2_InsCreditor", gErrhandler.LastErrMsg
End Function


Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREDITOR_NAME", Trim$(txtCreditorName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREDITOR_ADDR", Trim$(txtCreditorAddr.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_ID", mCBank(cboBank.listindex + 1, COL_BANK.C_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_NO", Trim$(Unformat_BookBankNo(mskBookNo.Text))) Then GoTo BEFORE_EXIT

   AddVar = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Sub SetUI()
On Error GoTo ErrHandle
   Dim i As Integer
   
   i = 0
   Call SetSmartTextBoxProperty(txtCreditorName, i, , , 100)
   Call SetSmartTextBoxProperty(txtCreditorAddr, i, , , 250)
   Call SetCtrlProperty(cboBank, i)
   Call SetCtrlProperty(mskBookNo, i)

   txtCreditorName.Locked = False
   txtCreditorAddr.Locked = False

   If mCreditorName <> "" Then
      txtCreditorName.Text = mCreditorName
      txtCreditorName.Locked = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUi")
   err.Raise gErrhandler.LastErrNo, "SetUi", gErrhandler.LastErrMsg
End Sub

