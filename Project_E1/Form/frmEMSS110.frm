VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS110 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9555
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   9555
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint1 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   3825
      TabIndex        =   18
      Top             =   6615
      Width           =   915
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   24
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   14
      Top             =   6615
      Width           =   915
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   960
      TabIndex        =   15
      Top             =   6615
      Width           =   915
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   1920
      TabIndex        =   16
      Top             =   6615
      Width           =   915
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   22
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   23
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   2865
      TabIndex        =   17
      Top             =   6615
      Width           =   915
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6645
      Left            =   0
      TabIndex        =   0
      Top             =   -95
      Width           =   11715
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   3435
         Left            =   480
         TabIndex        =   1
         Top             =   660
         Width           =   10575
         Begin VB.CheckBox chkRent 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ให้เช่า"
            Height          =   255
            Left            =   2160
            TabIndex        =   8
            Top             =   2220
            Width           =   825
         End
         Begin VB.CommandButton cmdEng_id 
            Caption         =   "..."
            Height          =   300
            Left            =   2725
            Style           =   1  'Graphical
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   360
            Width           =   315
         End
         Begin VB.CheckBox chkActive 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   285
            Left            =   2160
            TabIndex        =   10
            Top             =   2520
            Width           =   1545
         End
         Begin VB.ComboBox cboType 
            Height          =   315
            Left            =   2160
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   1440
            Width           =   3735
         End
         Begin EMS.SmartTextBox txtId 
            Height          =   315
            Left            =   2160
            TabIndex        =   2
            Top             =   360
            Width           =   525
            _extentx        =   926
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            inputstyle      =   1
            maxlength       =   2
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            fixlength       =   0
         End
         Begin EMS.SmartTextBox txtName_thai 
            Height          =   315
            Left            =   2160
            TabIndex        =   4
            Top             =   720
            Width           =   7935
            _extentx        =   13996
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   50
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            fixlength       =   0
         End
         Begin EMS.SmartTextBox txtName_eng 
            Height          =   315
            Left            =   2160
            TabIndex        =   5
            Top             =   1080
            Width           =   7935
            _extentx        =   13996
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   50
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            fixlength       =   0
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   2160
            TabIndex        =   7
            Top             =   1800
            Width           =   7935
            _extentx        =   13996
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   250
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            fixlength       =   0
         End
         Begin VB.Label lblRent 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ให้บริการเช่า"
            Height          =   195
            Left            =   1170
            TabIndex        =   37
            Top             =   2220
            Width           =   915
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1350
            TabIndex        =   36
            Top             =   1830
            Width           =   735
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อเครื่องจักรกลภาษาอังกฤษ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   75
            TabIndex        =   35
            Top             =   1110
            Width           =   2010
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อเครื่องจักรกลภาษาไทย"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   75
            TabIndex        =   34
            Top             =   750
            Width           =   2010
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   75
            TabIndex        =   33
            Top             =   390
            Width           =   2010
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1350
            TabIndex        =   32
            Top             =   2520
            Width           =   735
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทมิเตอร์"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   870
            TabIndex        =   31
            Top             =   1470
            Width           =   1215
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   285
         Left            =   60
         TabIndex        =   26
         Top             =   6210
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   840
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   -15
            Width           =   2115
            _extentx        =   3731
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   32
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            fixlength       =   0
         End
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3780
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   -15
            Width           =   1935
            _extentx        =   3413
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            fixlength       =   0
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6480
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   -15
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   32
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            fixlength       =   0
         End
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9540
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   -15
            Width           =   1935
            _extentx        =   3413
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            fixlength       =   0
            alignment       =   2
         End
         Begin VB.Label Label28 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   30
            Top             =   30
            Width           =   675
         End
         Begin VB.Label Label27 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   3000
            TabIndex        =   29
            Top             =   30
            Width           =   855
         End
         Begin VB.Label Label26 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8580
            TabIndex        =   28
            Top             =   30
            Width           =   915
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5760
            TabIndex        =   27
            Top             =   30
            Width           =   735
         End
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   525
      Left            =   4770
      TabIndex        =   25
      Top             =   6510
      Width           =   4125
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1140
         TabIndex        =   20
         Top             =   150
         Width           =   2535
         _extentx        =   4471
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   90
         TabIndex        =   19
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   3690
         TabIndex        =   21
         Top             =   120
         Width           =   375
      End
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   -30
         Top             =   30
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         Filter          =   "*.txt"
      End
   End
End
Attribute VB_Name = "frmEMSS110"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS110"
Private Const SCREEN_ID = "EMSS110"
Private Const TITLE_NAME = "ข้อมูลรหัสเครื่องจักรกล"

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private Const CONST_COL_COUNT = 9
Private Const CONST_EQ_TYPE_NAME = 0
Private Const CONST_EQ_TYPE_NAME_EN = 1
Private Const CONST_SP_ID = 2
Private Const CONST_MARK = 3
Private Const CONST_STATUS = 4
Private Const CONST_USR_CRATE = 5
Private Const CONST_USR_DATE_CRATE = 6
Private Const CONST_USR_EDIT = 7
Private Const CONST_USR_DATE_EDIT = 8

Private iMode As Enum_ScrMode
Private data As Boolean
Private TypeID As String
Private bSetfocus As Boolean
Private mPrintFromEQ As String
Private mPrintToEQ As String

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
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
   
   data = False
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
Private Sub CheckData()
On Error GoTo ErrHandle

   If Len(Trim$(txtId.Text)) = 2 Then
      If Not LoadData Then
         txtId.Text = ""
         Call ClearField
         mLock.UnlockUI
         txtId.SetFocus
         iMode = Initial
      Else
         iMode = Ready
      End If
   Else
      'txtId.Text = ""
      If Not IsNumeric(txtId.Text) Or Len(Trim$(txtId.Text)) <> 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtId.SetFocus
         GoTo BEFORE_EXIT
      End If
      Call ClearField
      mLock.UnlockUI
      'txtId.SetFocus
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
      txtId.SetFocus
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
Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtId.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtId.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbHourglass
   If DeleteData Then
      iMode = Initial
      Call ClearField
      mLock.UnlockUI
      txtId.SetFocus
   Else
      iMode = Ready
   End If
   
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   Screen.MousePointer = vbDefault
   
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

Private Sub cmdEng_id_Click()
On Error GoTo ErrHandle
Dim errCode As Long
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtId.Text = frm.gId
         If Not LoadData Then
            txtId.Text = ""
            Call ClearField
            mLock.UnlockUI
            txtId.SetFocus
            iMode = Initial
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
            GoTo BEFORE_EXIT
         End If
         iMode = Ready
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
      End If
      Unload frm
   Else
      Unload frm
   End If
   

   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_Click")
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


Private Sub cmdPrint1_Click()
On Error GoTo ErrHandle
Dim errCode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

' frmEMSS110p.Show vbModal
'
'   If frmEMSS110p.SelectPrint Then
'      mPrintFromEQ = frmEMSS110p.FromEQ
'      mPrintToEQ = frmEMSS110p.ToEQ
'      Unload frmEMSS110p

      If Not PrintReport(errCode) Then GoTo BEFORE_EXIT

'   Else
'      Unload frmEMSS110p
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
   Load frmPreview
   Set clsReport = New clsRptEMSM110
   Set pVSP = frmPreview.mSVSP
   clsReport.LET_VSP = pVSP
'   clsReport.FROM_EQ = mPrintFromEQ
'   clsReport.TO_EQ = mPrintToEQ
   
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
   
   pSuccess = clsReport.PrintReport
   If pSuccess Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   Else
      If Not frmPreview Is Nothing Then
         Unload frmPreview
      End If
   End If
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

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
         data = False
      End If
   ElseIf iMode = edit Then
      If UpdateData Then
         Call CheckData
      End If
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   Dim errCode As Long
   Dim frm As frmEMSS129
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtId.Text = frm.gId
         If Not LoadData Then
            txtId.Text = ""
            Call ClearField
            mLock.UnlockUI
            txtId.SetFocus
            iMode = Initial
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
            GoTo BEFORE_EXIT
         End If
         Call SaveOld
         iMode = Ready
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
      End If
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

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectFile
   
   DoEvents
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      'cmdToFile.Enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   If bSetfocus Then mLock.UnlockUI: txtId.SetFocus: bSetfocus = False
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
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdEng_id.tag = "SEARCH"
   cmdPrint1.tag = "PRINT"

   Call InitForm_Style(Me, True, True, True)
   iMode = Initial
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   TypeID = ""
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call SelectDataCombo
   bSetfocus = True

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

Private Sub SelectDataCombo()
On Error GoTo ErrHandle
   
   With cboType
      .AddItem SP_DESC1
      .AddItem SP_DESC2
      .AddItem SP_DESC3
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDataCombo")
   Err.Raise gErrhandler.LastErrNo, "SelectDataCombo", gErrhandler.LastErrMsg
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

Private Sub ClearAllData()
On Error GoTo ErrHandle

   txtName_thai.Text = ""
   txtName_eng.Text = ""
   cboType.listindex = -1
   txtRemark.Text = ""
   chkActive.value = 0
   chkRent.value = 0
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

Private Function SaveEvent() As Boolean
On Error GoTo ErrHandle

   SaveEvent = False

   Select Case iMode
      Case Add
         Call DoAdd
   End Select
   
   SaveEvent = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveEvent")
   Err.Raise gErrhandler.LastErrNo, "SaveEvent", gErrhandler.LastErrMsg
End Function

Private Function DoAdd() As Boolean
On Error GoTo ErrHandle
'Dim pSASD As Long
'Dim rcode As Long
'Dim Rowcount As Long
'Dim sData As String
'Dim pData() As String
'Dim i As Long
'Dim bStatus As String
'Dim EQ_MAKE_NAME As String
'Dim id As String
'
'   DoAdd = False
'
'   mCArray.Clear
'
'   pSASD = gSASc.SASDAlloc
'
'   If Not SASDClear(gSASc, pSASD) Then Call MsgBox("SASD Clear Fail", vbCritical, "Error"): GoTo BEFORE_EXIT
'
'   id = Trim$(txtEng_id.Text)
'
'   If Not gSASc.SASDAddVar(pSASD, "EQ_TYPE_CODE", "" & id & "") Then
'       MsgBox "ERR[SERVICE_OPTIONAL] : " & gSASc.GetLastError
'
'   End If
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, 60)
'
'   If rcode <= 0 Then
'      MsgBox "SASD Call Service Error : " & gSASc.GetLastError
'      GoTo BEFORE_EXIT
'   End If
'
'   If val(sData) = RET_INVALID_NOT_NULL Then
'
'      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'      MsgBox "Error Require AddVariable" & sData, vbCritical
'      GoTo BEFORE_EXIT
'
'   ElseIf val(sData) = RET_DATA_NOT_FOUND Then
'
'   ElseIf val(sData) = RET_INVALID_DATABASE Then
'
'      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'      MsgBox "Error Execute Error" & sData, vbCritical
'      GoTo BEFORE_EXIT
'
'   End If
'
'   txtEng_name_thai.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME[0]")
'   txtEng_name_eng.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME_EN[0]")
'   cboUnit.ListIndex = val(gSASc.SASDGetValue(rcode, "SP_ID[0]")) - 1
'   txtRemark.Text = gSASc.SASDGetValue(rcode, "REMARK[0]")
'   bStatus = gSASc.SASDGetValue(rcode, "STATUS[0]")
'   If bStatus = "Y" Then
'      chkActive.Value = 1
'   Else
'      chkActive.Value = 0
'   End If
'   txtCreateUser(0).Text = gSASc.SASDGetValue(rcode, "CREATE_USER[0]")
'   txtCreateDate.Text = UserDate(gSASc.SASDGetValue(rcode, "CREATE_DATETIME[0]"))
'   txtUpdateUser.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER[0]")
'   txtUpdateDate.Text = UserDate(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME[0]"))
'
'   LoadData = True
'
'

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoAdd")
   Err.Raise gErrhandler.LastErrNo, "DoAdd", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmEMSS110 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtId_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtId_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtId_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtId)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtId_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtId_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtId_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim temp As String
Dim errCode As Long

   If iMode <> Add Then
      If KeyCode = 13 Then
         If Trim$(txtId.Text) = "" Then
            iMode = Initial
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
            Call ClearAllData
            mLock.UnlockUI
            txtId.SetFocus
            GoTo BEFORE_EXIT
         ElseIf iMode <> Add Then
            If Not CheckKeyDown_Permission(cmdEng_id.tag, KeyCode) Then GoTo BEFORE_EXIT
            Call CheckData
         End If
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtId_KeyDown")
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
Dim sData As String
Dim sChek As String
Dim sRent As String
Dim sID As String
Dim sType As String

LoadData = False
   
   sID = Trim$(txtId.Text)
   If Len(sID) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label41.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtId.SetFocus
      GoTo BEFORE_EXIT:
   End If

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label41.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   txtName_thai.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   txtName_eng.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME_EN")
   sType = gSaSc.SASDGetValue(rcode, "SP_ID")
   
   If sType = 1 Then
      cboType.listindex = 0
   ElseIf sType = 2 Then
      cboType.listindex = 1
   ElseIf sType = 3 Then
      cboType.listindex = 2
   End If
   
   txtRemark.Text = gSaSc.SASDGetValue(rcode, "REMARK")
   
   sChek = gSaSc.SASDGetValue(rcode, "STATUS")
   If sChek = gSTATUS_OK Then
      chkActive.value = 1
   Else
      chkActive.value = 0
   End If
   
   sRent = gSaSc.SASDGetValue(rcode, "RENT_FLAG")
   If sRent = RENT_STATUS Then
      chkRent.value = 1
   Else
      chkRent.value = 0
   End If
   
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False

   If Trim$(txtId.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtId.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtId.Text) Or Len(Trim$(txtId.Text)) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtId.SetFocus
      GoTo BEFORE_EXIT:
   End If
   
   If Trim$(txtName_thai.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อเครื่องจักรกลภาษาไทย", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtName_thai.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtName_eng.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อเครื่องจักรกลภาษาอังกฤษ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtName_eng.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboType.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทมิเตอร์", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboType.SetFocus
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
Dim sID As String
Dim sThai As String
Dim sEng As String
Dim sPara As String
Dim sRemark As String
Dim sCheck As String
Dim sRent As String
Dim sData As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String
InsertData = False

   sID = Trim$(txtId.Text)
   sThai = Trim$(txtName_thai.Text)
   sEng = Trim$(txtName_eng.Text)
   sRemark = Trim$(txtRemark.Text)
   
   If cboType.listindex = 0 Then
      sPara = 1
   ElseIf cboType.listindex = 1 Then
      sPara = 2
   ElseIf cboType.listindex = 2 Then
      sPara = 3
   End If
   
   If val(chkActive.value) <> 0 Then
      sCheck = gSTATUS_OK
   Else
      sCheck = gSTATUS_CANCEL
   End If
   
   If val(chkRent.value) <> 0 Then
      sRent = RENT_STATUS
   Else
      sRent = NON_RENT_STATUS
   End If
   
   pSASD = gSaSc.SASDAlloc
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_NAME", sThai) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_NAME_EN", sEng) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SP_ID", sPara) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sCheck) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_FLAG", sRent) Then GoTo BEFORE_EXIT
   
   If sRemark <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   End If
   


   If Not CallService(gSaSc, "E1_InsEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "EQ_TYPE_CODE") > 0 Then
         txtId.SetFocus
      End If
      If InStr(pMsg, "EQ_TYPE_NAME") > 0 Then
         txtName_thai.SetFocus
      End If
      If InStr(pMsg, "EQ_TYPE_NAME_EN") > 0 Then
         txtName_eng.SetFocus
      End If
   End If
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Add_Data_Fail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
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
Dim sID As String
Dim sThai As String
Dim sEng As String
Dim sPara As String
Dim sRemark As String
Dim sCheck As String
Dim sRent As String
Dim sData As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String

UpdateData = False

   sID = Trim$(txtId.Text)
   sThai = Trim$(txtName_thai.Text)
   sEng = Trim$(txtName_eng.Text)
   sRemark = Trim$(txtRemark.Text)
   
   If cboType.listindex = 0 Then
      sPara = 1
   ElseIf cboType.listindex = 1 Then
      sPara = 2
   ElseIf cboType.listindex = 2 Then
      sPara = 3
   End If
   
   If val(chkActive.value) <> 0 Then
      sCheck = gSTATUS_OK
   Else
      sCheck = gSTATUS_CANCEL
   End If
   
   If val(chkRent.value) <> 0 Then
      sRent = RENT_STATUS
   Else
      sRent = NON_RENT_STATUS
   End If
   

   pSASD = gSaSc.SASDAlloc
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_NAME", sThai) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_NAME_EN", sEng) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SP_ID", sPara) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sCheck) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_FLAG", sRent) Then GoTo BEFORE_EXIT
   
   If sRemark <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "E1_UpdEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT


   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "EQ_TYPE_CODE") > 0 Then
         txtId.SetFocus
      End If
      If InStr(pMsg, "EQ_TYPE_NAME") > 0 Then
         txtName_thai.SetFocus
      End If
      If InStr(pMsg, "EQ_TYPE_NAME_EN") > 0 Then
         txtName_eng.SetFocus
      End If
   End If
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(edit_Data_Fail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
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
Dim sID As String

DeleteData = False

   sID = Trim$(txtId.Text)

   pSASD = gSaSc.SASDAlloc
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_DelEquipType", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_DELETE_FAIL, , "E1_DelEquipType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_DelEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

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

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = True
            End If
            If TypeOf obj Is ComboBox Then
               obj.enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = False
            End If
         Next obj
         cmdEng_id.enabled = cBoolTag(cmdEng_id.tag)
         txtId.Locked = False
         cmdPrint1.enabled = cBoolTag(cmdPrint1.tag)
         
         fraToFile.Visible = True
         
         fraToFile.enabled = True
         chkToFile.enabled = True
         txtToFile.enabled = True
         cmdToFile.enabled = True
      Case Add
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is ComboBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = True
            End If
         Next obj
         cmdEng_id.enabled = False
         If txtId.enabled And txtId.Visible Then
            mLock.UnlockUI
            txtId.SetFocus
         End If
         cmdPrint1.enabled = False
         
         fraToFile.Visible = False
         
         fraToFile.enabled = False
         chkToFile.enabled = False
         txtToFile.enabled = False
         cmdToFile.enabled = False
      Case edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is ComboBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = True
            End If
         Next obj
         cmdEng_id.enabled = False
         txtId.enabled = False
         txtId.Locked = True
         If txtName_thai.enabled And txtName_thai.Visible Then
            mLock.UnlockUI
            txtName_thai.SetFocus
         End If
         cmdPrint1.enabled = False
         
         fraToFile.Visible = False
         
         fraToFile.enabled = False
         chkToFile.enabled = False
         txtToFile.enabled = False
         cmdToFile.enabled = False
      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = True
            End If
            If TypeOf obj Is ComboBox Then
               obj.enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = False
            End If
         Next obj
         cmdEng_id.enabled = cBoolTag(cmdEng_id.tag)
         txtId.Locked = False
         cmdPrint1.enabled = cBoolTag(cmdPrint1.tag)
         
         fraToFile.Visible = True
         
         fraToFile.enabled = True
         chkToFile.enabled = True
         txtToFile.enabled = True
         cmdToFile.enabled = True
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

Private Sub SaveOld()
On Error GoTo ErrHandle

   TypeID = Trim$(txtId.Text)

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
       End If
       If (TypeOf obj Is ComboBox) Then
           obj.listindex = -1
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

   If TypeID <> "" Then
      txtId.Text = TypeID
      If Not LoadData Then
         txtId.Text = ""
         Call ClearField
         mLock.UnlockUI
         txtId.SetFocus
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "StoreOld")
   Err.Raise gErrhandler.LastErrNo, "StoreOld", gErrhandler.LastErrMsg
End Sub

Private Sub txtName_eng_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtName_eng)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtName_eng_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtName_thai_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtName_thai)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtName_thai_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRemark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
