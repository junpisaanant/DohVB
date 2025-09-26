VERSION 5.00
Begin VB.Form frmEMSS321b 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ประวัติมิเตอร์สะสม"
   ClientHeight    =   1725
   ClientLeft      =   2910
   ClientTop       =   3600
   ClientWidth     =   5775
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1725
   ScaleWidth      =   5775
   Begin VB.Frame fra1 
      BackColor       =   &H00FFFFFF&
      Height          =   1605
      Left            =   60
      TabIndex        =   5
      Top             =   60
      Width           =   5655
      Begin VB.ComboBox cboMonth 
         Height          =   315
         ItemData        =   "frmEMSS321b.frx":0000
         Left            =   1170
         List            =   "frmEMSS321b.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   900
         Width           =   2055
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   4380
         TabIndex        =   4
         Top             =   870
         Width           =   1100
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ก่อนพิมพ์"
         Height          =   300
         Left            =   4380
         TabIndex        =   1
         Top             =   510
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   3750
         TabIndex        =   3
         Top             =   900
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "2546"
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
      Begin EMS.SmartTextBox txtDohNo 
         Height          =   315
         Left            =   1710
         TabIndex        =   0
         Top             =   510
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   12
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
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน"
         Height          =   255
         Left            =   270
         TabIndex        =   7
         Top             =   900
         Width           =   855
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พ.ศ."
         Height          =   255
         Left            =   3270
         TabIndex        =   6
         Top             =   900
         Width           =   435
      End
      Begin VB.Label lblPlace 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   195
         Left            =   105
         TabIndex        =   8
         Top             =   510
         Width           =   1560
      End
   End
End
Attribute VB_Name = "frmEMSS321b"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mMP As Long

Private mDohId As String
Private mDohNo As String
Private mYear As String
Private mMonth As String

Private Const TITLE_NAME As String = "ประวัติมิเตอร์สะสม"
Private Const MODULE_NAME As String = "frmEMSS321b"
Private mLock As clsLockUI

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If cboMonth.listindex < 0 Then
      MsgBox GetMsg(Require_Data_Combo, "ประจำเดือน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If cboMonth.enabled Then
         cboMonth.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Year(txtYear, True, " พ.ศ.") Then
      Me.enabled = True
      If txtYear.enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim mClsReport As clsReport
Dim errcode As Long
Dim sMonth As String
Dim sDatetime As String

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   sDatetime = GetServerUserDate(True)
   sMonth = Format$((cboMonth.listindex + 1), "00")

   Set mClsReport = New clsRptEMSR314
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP

   '===== Service Parameter ==========
   Call mClsReport.ClearParam
   Call mClsReport.AddParam(Trim$(mDohId), "DOH_ID")
   Call mClsReport.AddParam((gUser.Org_Code & "-" & gUser.Org_SubCode & " " & gUser.ORG_NAME), "ORG_NAME")
   Call mClsReport.AddParam(Trim$(txtYear.Text) & sMonth, "YEAR_MONTH")
   Call mClsReport.AddParam(sDatetime, "DATETIME")
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   Unload Me
   
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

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

Private Sub Form_Load()
On Error GoTo ErrHandle

   Dim i As Long
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mMP = Screen.MousePointer

   Call InitForm_Style(Me, True, True)
   Call CenterForm(Me)

   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   txtDohNo.Locked = True
   
   txtDohNo.Text = mDohNo
   cboMonth.Clear
   For i = 1 To UBound(LongMonthTH)
      cboMonth.AddItem LongMonthTH(i)
   Next i
   If val(mMonth) - 1 >= 0 Then
      cboMonth.listindex = mMonth - 1
   Else
      cboMonth.listindex = 0
   End If
   txtYear.Text = mYear

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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

   Set mLock = Nothing
   Screen.MousePointer = mMP
   Set frmEMSS321b = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Let letDohID(pData As String)
   mDohId = pData
End Property

Public Property Let letDohNo(pData As String)
  mDohNo = pData
End Property

Public Property Let letYear(pData As String)
   mYear = pData
End Property

Public Property Let letMonth(pData As String)
   mMonth = pData
End Property
