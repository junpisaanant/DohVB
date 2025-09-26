VERSION 5.00
Begin VB.Form frmACCS435 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4180
      TabIndex        =   13
      Top             =   6585
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10415
      TabIndex        =   15
      Top             =   6585
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   14
      Top             =   6585
      Width           =   1300
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2800
      TabIndex        =   12
      Top             =   6585
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1420
      TabIndex        =   11
      Top             =   6585
      Width           =   1300
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   60
      TabIndex        =   10
      Top             =   6585
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10415
      TabIndex        =   16
      Top             =   6585
      Width           =   1300
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FFFFFF&
      Height          =   6615
      Left            =   60
      TabIndex        =   17
      Top             =   -90
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   3015
         Left            =   525
         TabIndex        =   0
         Top             =   720
         Width           =   10425
         Begin VB.CheckBox chkSurvey 
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มครุภัณฑ์สำรวจ"
            Height          =   315
            Left            =   7200
            TabIndex        =   29
            Top             =   480
            Width           =   1695
         End
         Begin VB.CheckBox chkOffEq 
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มเครื่องใช้สำนักงาน"
            Height          =   315
            Left            =   4995
            TabIndex        =   28
            Top             =   480
            Width           =   1935
         End
         Begin VB.CheckBox chkActive 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   315
            Left            =   2475
            TabIndex        =   5
            Top             =   1960
            Width           =   945
         End
         Begin VB.CommandButton cmdBrand_id 
            Caption         =   "..."
            Height          =   315
            Left            =   3165
            Style           =   1  'Graphical
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   480
            Width           =   420
         End
         Begin EMS.SmartTextBox txtBrand_id 
            Height          =   315
            Left            =   2475
            TabIndex        =   1
            Top             =   480
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   5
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   630
            Left            =   2475
            TabIndex        =   4
            Top             =   1230
            Width           =   7575
            _ExtentX        =   13361
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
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
         Begin EMS.SmartTextBox txtBrand_thai 
            Height          =   315
            Left            =   2475
            TabIndex        =   3
            Top             =   860
            Width           =   7575
            _ExtentX        =   13361
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ใช้กับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4500
            TabIndex        =   27
            Top             =   540
            Width           =   405
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1935
            TabIndex        =   26
            Top             =   2020
            Width           =   465
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1725
            TabIndex        =   25
            Top             =   1290
            Width           =   675
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสยี่ห้อครุภัณฑ์"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   1260
            TabIndex        =   24
            Top             =   540
            Width           =   1140
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อยี่ห้อครุภัณฑ์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1350
            TabIndex        =   23
            Top             =   915
            Width           =   1050
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   18
         Top             =   6060
         Width           =   11295
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   32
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3300
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   135
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   32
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9240
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   135
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5400
            TabIndex        =   22
            Top             =   180
            Width           =   735
         End
         Begin VB.Label Label26 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8280
            TabIndex        =   21
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label27 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   20
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label28 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   19
            Top             =   180
            Width           =   555
         End
      End
   End
End
Attribute VB_Name = "frmACCS435"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME  As String = "frmACCS435"
Private Const SCREEN_ID = "ACCS435"
Private Const TITLE_NAME = "ข้อมูลยี่ห้อครุภัณฑ์"
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private iMode As Enum_ScrMode
Private data As Boolean
Private BrandID As String

Private mPrintFromEQ As String
Private mPrintToEQ As String

Private Enum MAKE_COL
   COL_SEQ
   COL_OFF_EQ_MAKE_ID
   COL_OFF_EQ_CODE
   COL_OFF_EQ_NAME
   COL_USE_FLAG
   COL_REMARK
   COL_OFF_EQ_USE
   COL_SURVEY_USE
   COL_CREATE_USER
   COL_CREATE_DATETIME
   COL_UPDATE_USER
   COL_UPDATE_DATETIME
   COL_COUNT1
End Enum


Private Sub cmdPrint1_Click()
On Error GoTo ErrHandle
Dim errCode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

' frmACCS436.show vbModal
'
'   If frmACCS435p.SelectPrint Then
'      mPrintFromEQ = frmACCS436.FromEQ
'      mPrintToEQ = frmACCS436.ToEQ
'      Unload frmACCS435
'
'      If Not PrintReport(errCode) Then GoTo BEFORE_EXIT
'
'   Else
'      Unload frmACCS436
'   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function PrintReport(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As Object
Dim pVSP As SVSP
Dim pSuccess As Boolean
   PrintReport = False
'   Load frmPreview
'   Set clsReport = New clsRptEMSM111
'   Set pVSP = frmPreview.mSVSP
'   clsReport.LET_VSP = pVSP
'   clsReport.FROM_EQ = mPrintFromEQ
'   clsReport.TO_EQ = mPrintToEQ
'
'   If chkToFile.value Then
'      frmPreview.mSVSP.SaveFile = True
'      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
'      Call frmPreview.mSVSP.OpenSaveFile
'   Else
'      frmPreview.mSVSP.SaveFile = False
'   End If
'
'   pSuccess = clsReport.PrintReport
'   If pSuccess Then
'      Call Openform_Child(frmPreview, frmMain.hWnd, True)
'   Else
'      If Not frmPreview Is Nothing Then
'         Unload frmPreview
'      End If
'   End If
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmACCS435 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub cmdBrand_id_Click()
On Error GoTo ErrHandle
Dim errCode As Long
Dim frm As frmACCS436
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Screen.MousePointer = vbHourglass
   Set frm = New frmACCS436
   Load frm
   frm.show vbModal
   If frm.Choose Then
      txtBrand_id.Text = frm.OffMakeCode
      If Not LoadData Then
         txtBrand_id.Text = ""
         txtBrand_id.tag = ""
         Call ClearField
         mLock.UnlockUI
         txtBrand_id.SetFocus
         data = False
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         GoTo BEFORE_EXIT
      End If
      Call SaveOld
      data = True
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
   Unload frm
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBrand_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtBrand_id.tag) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBrand_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT

   Screen.MousePointer = vbHourglass
   If DeleteData Then
      iMode = Initial
      Call ClearField
      mLock.UnlockUI
      txtBrand_id.SetFocus
   Else
      iMode = Ready
   End If
   Screen.MousePointer = vbDefault
   Call SetButton(iMode)
   Call SetMode(Me, iMode)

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   If Not ValidateData Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If InsertData Then
         Call CheckData
      Else
'         iMode = Add
'         Call SetMode(Me, iMode)
'         Call SetButton(iMode)
      End If
   ElseIf iMode = edit Then
      If UpdateData Then
         Call CheckData
      End If
   End If
   Screen.MousePointer = vbDefault
   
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

   If Trim$(txtBrand_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBrand_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtBrand_id.Text) Or Len(Trim$(txtBrand_id.Text)) <> 5 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label41.Caption, "ต้องมีขนาด 5 ตัวอักษร โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBrand_id.SetFocus
      GoTo BEFORE_EXIT:
   End If
   
   If Trim$(txtBrand_thai.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label1.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBrand_thai.SetFocus
      GoTo BEFORE_EXIT
   End If
      
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sBrandCode As String
Dim sBrandId As String
Dim sBrand_thai As String

Dim sRemark As String
Dim sCheck As String
Dim sData As String
Dim sOffEqUse As String
Dim sSurveyUse As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String

InsertData = False
   
   sBrandCode = Trim$(txtBrand_id.Text)
   sBrandId = Trim$(txtBrand_id.tag)
   sBrand_thai = Trim$(txtBrand_thai.Text)
   sRemark = Trim$(txtRemark.Text)
   sOffEqUse = "N"
   sSurveyUse = "N"
   If chkActive.value = 1 Then
      sCheck = gSTATUS_OK
   Else
      sCheck = gSTATUS_CANCEL
   End If

   If chkOffEq.value = 1 Then sOffEqUse = "Y"
   If chkSurvey.value = 1 Then sSurveyUse = "Y"

   pSASD = gSaSc.SASDAlloc
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_MAKE_CODE", sBrandCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_MAKE_NAME", sBrand_thai) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", sCheck) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_USE", sOffEqUse) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SURVEY_USE", sSurveyUse) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A4_InsOffEqMake", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   
  If Not SASDShow_Return_Insert(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sBrandCode As String
Dim sBrandId As String
Dim sBrand_thai As String
Dim sBrand_eng As String
Dim sRemark As String
Dim sCheck As String
Dim sOffEqUse As String
Dim sSurveyUse As String
Dim sData As String
Dim UserID As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String

UpdateData = False

   sBrandCode = Trim$(txtBrand_id.Text)
   sBrandId = Trim$(txtBrand_id.tag)
   sBrand_thai = Trim$(txtBrand_thai.Text)
   sOffEqUse = "N"
   sSurveyUse = "N"

   sRemark = Trim$(txtRemark.Text)
   If chkActive.value = 1 Then
      sCheck = gSTATUS_OK
   Else
      sCheck = gSTATUS_CANCEL
   End If

   If chkOffEq.value = 1 Then sOffEqUse = "Y"
   If chkSurvey.value = 1 Then sSurveyUse = "Y"
   
   pSASD = gSaSc.SASDAlloc
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_MAKE_CODE", sBrandCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_MAKE_ID", sBrandId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_MAKE_NAME", sBrand_thai) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", sCheck) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_USE", sOffEqUse) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SURVEY_USE", sSurveyUse) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A4_UpdOffEqMake", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

  If Not SASDShow_Return_Update(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim sBrandId As String

DeleteData = False

   sBrandId = Trim$(txtBrand_id.tag)

   pSASD = gSaSc.SASDAlloc
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_MAKE_ID", sBrandId) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A4_DelOffEqMake", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim errCode As Long
Dim frm As frmACCS436
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmACCS436
   Load frm
   frm.show vbModal
   If frm.Choose Then
      txtBrand_id.Text = frm.OffMakeCode
      txtBrand_id.tag = frm.OffMakeID
      If Not LoadData Then
         txtBrand_id.Text = ""
         txtBrand_id.tag = ""
         Call ClearField
         mLock.UnlockUI
         txtBrand_id.SetFocus
         data = False
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         GoTo BEFORE_EXIT
      End If
      Call SaveOld
      data = True
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
   Unload frm
   Screen.MousePointer = vbDefault
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   mLock.UnlockUI
   Exit Sub
   
ErrHandle:
   mLock.UnlockUI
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
'   cmdAdd.tag = "ADD"
'   cmdEdit.tag = "EDIT"
'   cmdDelete.tag = "DELETE"
'   cmdSearch.tag = "SEARCH"
'   cmdBrand_id.tag = "SEARCH"
'   cmdPrint1.tag = "PRINT"
   
   Call InitForm_Style(Me, True, True, True)
   iMode = Initial
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   BrandID = ""
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
'   cmdDate.Picture = LoadResPicture("CALENDAR", 0) 'ใส่รูปให้ปฏิทิน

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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   iMode = Add
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   chkActive.value = 1
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      Call ClearField
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      mLock.UnlockUI
      txtBrand_id.SetFocus
   Else
      Call CheckData
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CheckData()
On Error GoTo ErrHandle

   If Len(Trim$(txtBrand_id.Text)) = 5 Then
      If Not LoadData Then
         txtBrand_id.Text = ""
         txtBrand_id.tag = ""
         Call ClearField
         mLock.UnlockUI
         txtBrand_id.SetFocus
         iMode = Initial
      Else
         iMode = Ready
      End If
   Else
      txtBrand_id.Text = ""
      txtBrand_id.tag = ""
      Call ClearField
      mLock.UnlockUI
      txtBrand_id.SetFocus
      iMode = Initial
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckData")
   Err.Raise gErrhandler.LastErrNo, "CheckData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub txtBrand_id_Change()
On Error GoTo ErrHandle
   If iMode = Add Then
'      Call ClearAllData
'      chkActive.Value = 1
   ElseIf iMode = edit Then
      Call ClearAllData
   Else
      iMode = Initial
      Call ClearAllData
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_id_Change")
   Err.Raise gErrhandler.LastErrNo, "txtBrand_id_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtBrand_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtBrand_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtBrand_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtBrand_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim temp As String
Dim errCode As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode <> 13 Then GoTo BEFORE_EXIT
   If Trim$(txtBrand_id.Text) = "" Then
      data = False
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      Call ClearField
      mLock.UnlockUI
      txtBrand_id.SetFocus
      GoTo BEFORE_EXIT
   ElseIf iMode <> Add Then
      If Not CheckKeyDown_Permission(cmdBrand_id.tag, KeyCode) Then GoTo BEFORE_EXIT
      If Len(Trim$(txtBrand_id.Text)) <> 5 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtBrand_id.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not LoadData Then
         temp = txtBrand_id.Text
         data = False
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         Call ClearField
         txtBrand_id.Text = temp
         mLock.UnlockUI
         txtBrand_id.SetFocus
         GoTo BEFORE_EXIT
      Else
         Call SaveOld
         data = True
         iMode = Ready
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
      End If
   End If



BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pdata() As String
Dim i As Long
Dim cls As clsPipeData
Dim sData As String
Dim sChek As String
Dim sBrandCode As String

   LoadData = False
   
   sBrandCode = Trim$(txtBrand_id.Text)

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_MAKE_CODE", sBrandCode) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A4_LstOffEqMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
   
   Set cls = New clsPipeData
   ReDim pdata(MAKE_COL.COL_COUNT1) As String
   
   With cls
      If Not .init(gSaSc, ColumnPipe, RowCount, MAKE_COL.COL_COUNT1, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(MAKE_COL.COL_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
      Call .SetValue(MAKE_COL.COL_OFF_EQ_CODE, "OFF_EQ_MAKE_CODE")
      Call .SetValue(MAKE_COL.COL_OFF_EQ_NAME, "OFF_EQ_MAKE_NAME")
      Call .SetValue(MAKE_COL.COL_USE_FLAG, "USE_FLAG")
      Call .SetValue(MAKE_COL.COL_OFF_EQ_USE, "OFF_EQ_USE")
      Call .SetValue(MAKE_COL.COL_SURVEY_USE, "SURVEY_USE")
      Call .SetValue(MAKE_COL.COL_REMARK, "REMARK")
      Call .SetValue(MAKE_COL.COL_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(MAKE_COL.COL_CREATE_USER, "CREATE_USER")
      Call .SetValue(MAKE_COL.COL_UPDATE_DATETIME, "UPDATE_DATETIME")
      Call .SetValue(MAKE_COL.COL_UPDATE_USER, "UPDATE_USER")
      
      For i = 1 To RowCount
         pdata(MAKE_COL.COL_SEQ) = Format_Number(i, 0)
         pdata(MAKE_COL.COL_OFF_EQ_MAKE_ID) = .GetValue(MAKE_COL.COL_OFF_EQ_MAKE_ID)
         pdata(MAKE_COL.COL_OFF_EQ_CODE) = .GetValue(MAKE_COL.COL_OFF_EQ_CODE)
         pdata(MAKE_COL.COL_OFF_EQ_NAME) = .GetValue(MAKE_COL.COL_OFF_EQ_NAME)
         pdata(MAKE_COL.COL_USE_FLAG) = .GetValue(MAKE_COL.COL_USE_FLAG)
         pdata(MAKE_COL.COL_OFF_EQ_USE) = .GetValue(MAKE_COL.COL_OFF_EQ_USE)
         pdata(MAKE_COL.COL_SURVEY_USE) = .GetValue(MAKE_COL.COL_SURVEY_USE)
         pdata(MAKE_COL.COL_REMARK) = .GetValue(MAKE_COL.COL_REMARK)
         pdata(MAKE_COL.COL_CREATE_DATETIME) = ThaiDate(.GetValue(MAKE_COL.COL_CREATE_DATETIME))
         pdata(MAKE_COL.COL_CREATE_USER) = .GetValue(MAKE_COL.COL_CREATE_USER)
         pdata(MAKE_COL.COL_UPDATE_DATETIME) = ThaiDate(.GetValue(MAKE_COL.COL_UPDATE_DATETIME))
         pdata(MAKE_COL.COL_UPDATE_USER) = .GetValue(MAKE_COL.COL_UPDATE_USER)
         
      Next i
      
   End With

   'Output Data
   txtBrand_id.tag = pdata(MAKE_COL.COL_OFF_EQ_MAKE_ID)
   txtBrand_thai.Text = pdata(MAKE_COL.COL_OFF_EQ_NAME)
   txtRemark.Text = pdata(MAKE_COL.COL_REMARK)
   sChek = pdata(MAKE_COL.COL_USE_FLAG)
   If sChek = gSTATUS_OK Then
      chkActive.value = 1
   Else
      chkActive.value = 0
   End If
   
   sChek = pdata(MAKE_COL.COL_OFF_EQ_USE)
   If sChek = gSTATUS_OK Then
      chkOffEq.value = 1
   Else
      chkOffEq.value = 0
   End If
   
   sChek = pdata(MAKE_COL.COL_SURVEY_USE)
   If sChek = gSTATUS_OK Then
      chkSurvey.value = 1
   Else
      chkSurvey.value = 0
   End If
   
   txtCreateUser.Text = pdata(MAKE_COL.COL_CREATE_USER)
   txtCreateDate.Text = pdata(MAKE_COL.COL_CREATE_DATETIME)
   txtUpdateUser.Text = pdata(MAKE_COL.COL_UPDATE_USER)
   txtUpdateDate.Text = pdata(MAKE_COL.COL_UPDATE_DATETIME)
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = True
            End If
            If TypeOf obj Is ComboBox Then
               obj.Enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = False
            End If
         Next obj
         cmdBrand_id.Enabled = cBoolTag(cmdBrand_id.tag)
         txtBrand_id.Locked = False

      Case Add
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is ComboBox Then
               obj.Enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = True
            End If
         Next obj
         cmdBrand_id.Enabled = False
         If txtBrand_id.Enabled And txtBrand_id.Visible Then
            mLock.UnlockUI
            txtBrand_id.SetFocus
         End If
      Case edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is ComboBox Then
               obj.Enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = True
            End If
         Next obj
         cmdBrand_id.Enabled = False
         txtBrand_id.Enabled = False
         If txtBrand_thai.Enabled And txtBrand_thai.Visible Then
            mLock.UnlockUI
            txtBrand_thai.SetFocus
         End If
      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = True
            End If
            If TypeOf obj Is ComboBox Then
               obj.Enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = False
            End If
         Next obj
         cmdBrand_id.Enabled = cBoolTag(cmdBrand_id.tag)
         txtBrand_id.Locked = False
   End Select
   
      txtCreateUser.Locked = True
      txtCreateDate.Locked = True
      txtUpdateUser.Locked = True
      txtUpdateDate.Locked = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub ClearAllData()
On Error GoTo ErrHandle

   txtBrand_id.tag = ""
   txtBrand_thai.Text = ""
   txtRemark.Text = ""
   chkActive.value = 0
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData")
   Err.Raise gErrhandler.LastErrNo, "ClearAllData", gErrhandler.LastErrMsg
End Sub
Private Sub SaveOld()
On Error GoTo ErrHandle
'
'   BrandID = Trim$(txtBrand_id.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   Err.Raise gErrhandler.LastErrNo, "SaveOld", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
           obj.tag = ""
       End If
       If (TypeOf obj Is CheckBox) Then
           obj.value = False
       End If
   Next obj
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub StoreOld()
On Error GoTo ErrHandle

   If BrandID <> "" Then
      txtBrand_id.Text = BrandID
      Call LoadData
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "StoreOld")
   Err.Raise gErrhandler.LastErrNo, "StoreOld", gErrhandler.LastErrMsg
End Sub

Private Sub txtBrand_thai_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtBrand_thai)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_thai_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtBrand_thai_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRemark)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtRemark_GotFocus", gErrhandler.LastErrMsg
End Sub
