VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS264_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เปลี่ยนชื่อ/รหัส"
   ClientHeight    =   4125
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5985
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4125
   ScaleWidth      =   5985
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "ปิด"
      Height          =   360
      Left            =   4560
      MaskColor       =   &H80000012&
      TabIndex        =   7
      Top             =   3555
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   4245
      Left            =   45
      TabIndex        =   0
      Top             =   0
      Width           =   5775
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   3240
         TabIndex        =   6
         Top             =   3555
         Width           =   1170
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   1905
         Left            =   180
         TabIndex        =   9
         Top             =   1485
         Width           =   5505
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1665
            TabIndex        =   5
            Top             =   1350
            Width           =   3660
            _ExtentX        =   6456
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2835
            Style           =   1  'Graphical
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   270
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1680
            TabIndex        =   1
            Top             =   270
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRenterNameNew 
            Height          =   315
            Left            =   1665
            TabIndex        =   4
            Top             =   990
            Width           =   3660
            _ExtentX        =   6456
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtRenterCodeNew 
            Height          =   315
            Left            =   1665
            TabIndex        =   3
            Top             =   630
            Width           =   780
            _ExtentX        =   1376
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   5
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.Label lblStartDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่เริ่มใช้"
            ForeColor       =   &H00FF0000&
            Height          =   375
            Left            =   650
            TabIndex        =   17
            Top             =   270
            Width           =   975
         End
         Begin VB.Label lblRemark 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   945
            TabIndex        =   16
            Top             =   1350
            Width           =   675
         End
         Begin VB.Label lblRenterCodeNew 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสหน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   650
            TabIndex        =   15
            Top             =   630
            Width           =   975
         End
         Begin VB.Label lblRenterNameNew 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ขื่อหน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   720
            TabIndex        =   14
            Top             =   990
            Width           =   870
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1230
         Left            =   180
         TabIndex        =   8
         Top             =   135
         Width           =   5505
         Begin EMS.SmartTextBox txtRenterNameOld 
            Height          =   315
            Left            =   1665
            TabIndex        =   13
            Top             =   675
            Width           =   3660
            _ExtentX        =   6456
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtRenterCodeOld 
            Height          =   315
            Left            =   1665
            TabIndex        =   11
            Top             =   270
            Width           =   780
            _ExtentX        =   1376
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.Label lblRenterNameOld 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ขื่อหน่วยงาน"
            Height          =   195
            Left            =   735
            TabIndex        =   12
            Top             =   675
            Width           =   870
         End
         Begin VB.Label lblRenterCodeOld 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสหน่วยงาน"
            Height          =   195
            Left            =   645
            TabIndex        =   10
            Top             =   270
            Width           =   975
         End
      End
   End
End
Attribute VB_Name = "frmEMSS264_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS264_2"
Private Const SCREEN_ID = "EMSS264_2"
Private Const TITLE_NAME = "เปลี่ยนชื่อ/รหัส"

Private mSCREEN_NO As String
Private mLock As clsLockUI
Private iMode As Enum_ScrMode
Private Const FilterPic = "CSV (*.csv)|*.csv"

Private mRenterID As String
Private mRenterParentID As String
Private mRenterCode As String
Private mRenterName As String
Private mStartDate As String
Private mRemark As String
Private m_OPTION_STATUS As Boolean

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

Public Property Let gRENTER_ID(pData As String)
   mRenterID = pData
End Property

Public Property Let gRENTER_PARENT_ID(pData As String)
   mRenterParentID = pData
End Property

Public Property Let gRENTER_CODE(pData As String)
   mRenterCode = pData
End Property

Public Property Let gRENTER_NAME(pData As String)
   mRenterName = pData
End Property

Public Property Let gSTART_DATE(pData As String)
   mStartDate = pData
End Property

Public Property Let gREMARK(pData As String)
   mRemark = pData
End Property



'===================================== Event =====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
Dim i As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

'   cmdAdd.Tag = "ADD"
'   cmdEdit.Tag = "EDIT"
'   cmdDelete.Tag = "DELETE"
'   cmdSearch.Tag = "SEARCH"
'   cmdDoc_no.Tag = "SEARCH"
'   cmdPrint.Tag = "PRINT"

   Call InitForm_Style(Me, True, True, True)
   iMode = Initial
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
  
   Call GetStartDateDefault
   Call GetDataField
   
  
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

'=================================================================================
Private Function GetStartDateDefault() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim pStartDate As String
Dim i As Long

   pStartDate = ""

   GetStartDateDefault = False
   
   pSASD = gSASc.SASDAlloc

   'input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENTER_ID", mRenterID) Then GoTo BEFORE_EXIT

   ' Call Service
   If Not CallService(gSASc, "E2_GetNewRenterUseDate", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
    pStartDate = SASDGetValue(gSASc, rcode, "START_DATE")
   If Trim$(pStartDate) = "" Then GoTo BEFORE_EXIT
   mStartDate = ThaiDate(pStartDate, True)

   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetStartDateDefault")
   Err.Raise gErrhandler.LastErrNo, "GetStartDateDefault", gErrhandler.LastErrMsg
End Function

Private Function GetDataField() As Boolean
On Error GoTo ErrHandle
Dim frm As frmEMSS264

   Set frm = New frmEMSS264
   
   mRenterID = mRenterID
   mRenterCode = mRenterCode
   mRenterName = mRenterName
   mStartDate = mStartDate
   mRemark = mRemark
   mRenterParentID = mRenterParentID
   
   txtRenterCodeOld.Text = mRenterCode
   txtRenterNameOld.Text = mRenterName
   
   mskDate.Text = mStartDate
   txtRenterCodeNew.Text = mRenterCode
   txtRenterNameNew.Text = mRenterName
   txtRemark.Text = mRemark
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataField")
   Err.Raise gErrhandler.LastErrNo, "GetDataField", gErrhandler.LastErrMsg
End Function


'==================================== Button =====================================

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Data Then GoTo BEFORE_EXIT
   
   If Not ChangeRenterIn Then GoTo BEFORE_EXIT

   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)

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

'=================================================================================

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim sProvince As String
Dim pStartDateInput As Long
Dim pStartDateFormBase As Long
Dim pTmp1 As String
Dim pTmp2 As String
Dim i As Long

   Validate_Data = False
   
   If Trim$(txtRenterCodeNew.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRenterCodeNew.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRenterCodeNew.enabled Then txtRenterCodeNew.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRenterNameNew.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRenterNameNew.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRenterNameNew.enabled Then txtRenterNameNew.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate.Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblStartDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate.enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate, , , lblStartDate.Caption, True, False) Then
      mLock.UnlockUI: If mskDate.enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   pTmp1 = DateDMY2YMD(Trim$(mskDate.Text))
   pTmp2 = DateDMY2YMD(mStartDate)
   pStartDateInput = val(Mid$(pTmp1, 1, 4) & Mid$(pTmp1, 6, 2) & Mid$(pTmp1, 9, 2))
   pStartDateFormBase = val(Mid$(pTmp2, 1, 4) & Mid$(pTmp2, 6, 2) & Mid$(pTmp2, 9, 2))

   If (pStartDateInput - pStartDateFormBase) < 0 Then
      Call MsgBox("วันที่เริ่มใช้ต้องมีค่าน้อยกว่าหรือเท่ากับข้อมูลเดิม", vbOKOnly, "แจ้งเตือน")
      mLock.UnlockUI: If mskDate.enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If


   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


Private Function ChangeRenterIn() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

   ChangeRenterIn = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_ChangeRenterIn", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Edit Data Complete
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

   ChangeRenterIn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ChangeRenterIn")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function


Private Function Input_InsVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim k As Long
Dim i As Long
Dim sRENTER_CODE As String
Dim sRENTER_NAME As String
Dim sSTART_DATE As String
Dim sREMARK As String

Input_InsVarData = False

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT


   If Not SASDAddVar(gSASc, pSASD, "RENTER_ID", mRenterID) Then
      GoTo BEFORE_EXIT
   End If

   sRENTER_CODE = Trim$(txtRenterCodeNew.Text)
   If Not SASDAddVar(gSASc, pSASD, "RENTER_CODE", sRENTER_CODE) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RENTER_PARENT_ID", mRenterParentID) Then
      GoTo BEFORE_EXIT
   End If
   
   sRENTER_NAME = Trim$(txtRenterNameNew.Text)
   If Not SASDAddVar(gSASc, pSASD, "RENTER_FIRST_NAME", sRENTER_NAME) Then
      GoTo BEFORE_EXIT
   End If
   
   sSTART_DATE = Trim$(DateDMY2YMD(mskDate.Text))
   If Not SASDAddVar(gSASc, pSASD, "START_DATE", sSTART_DATE) Then
      GoTo BEFORE_EXIT
   End If

   If txtRemark.Text <> "" Then
   sREMARK = Trim$(txtRemark.Text)
      If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then
      GoTo BEFORE_EXIT
   End If
   
   Input_InsVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_InsVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_InsVarData", gErrhandler.LastErrMsg
End Function


