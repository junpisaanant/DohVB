VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS111 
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
   Begin VB.CommandButton cmdPrint1 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   4125
      TabIndex        =   15
      Top             =   6585
      Width           =   975
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3120
      TabIndex        =   14
      Top             =   6585
      Width           =   975
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   21
      Top             =   6585
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   20
      Top             =   6585
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2100
      TabIndex        =   13
      Top             =   6585
      Width           =   975
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1080
      TabIndex        =   12
      Top             =   6585
      Width           =   975
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   60
      TabIndex        =   11
      Top             =   6585
      Width           =   975
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   22
      Top             =   6585
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6615
      Left            =   60
      TabIndex        =   23
      Top             =   -90
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   3015
         Left            =   525
         TabIndex        =   0
         Top             =   720
         Width           =   10425
         Begin VB.CheckBox chkActive 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   315
            Left            =   2475
            TabIndex        =   6
            Top             =   1875
            Width           =   1545
         End
         Begin VB.CommandButton cmdBrand_id 
            Caption         =   "..."
            Height          =   300
            Left            =   3045
            Style           =   1  'Graphical
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   480
            Width           =   315
         End
         Begin EMS.SmartTextBox txtBrand_id 
            Height          =   315
            Left            =   2475
            TabIndex        =   1
            Top             =   480
            Width           =   525
            _ExtentX        =   926
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   3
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
         Begin EMS.SmartTextBox txtBrand_eng 
            Height          =   315
            Left            =   2475
            TabIndex        =   4
            Top             =   1200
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
            Height          =   315
            Left            =   2475
            TabIndex        =   5
            Top             =   1560
            Width           =   7575
            _ExtentX        =   13361
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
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
         Begin EMS.SmartTextBox txtBrand_thai 
            Height          =   315
            Left            =   2475
            TabIndex        =   3
            Top             =   840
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
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1065
            TabIndex        =   33
            Top             =   1905
            Width           =   1335
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อยี่ห้อเครื่องจักรกลภาษาอังกฤษ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   75
            TabIndex        =   32
            Top             =   1200
            Width           =   2325
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1065
            TabIndex        =   31
            Top             =   1560
            Width           =   1335
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสยี่ห้อเครื่องจักรกล"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   75
            TabIndex        =   30
            Top             =   480
            Width           =   2325
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อยี่ห้อเครื่องจักรกลภาษาไทย"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   75
            TabIndex        =   29
            Top             =   840
            Width           =   2325
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   24
         Top             =   6060
         Width           =   11295
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   7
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
            TabIndex        =   8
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
            TabIndex        =   9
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
            TabIndex        =   10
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
            TabIndex        =   28
            Top             =   180
            Width           =   735
         End
         Begin VB.Label Label26 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8280
            TabIndex        =   27
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label27 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   26
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label28 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   25
            Top             =   180
            Width           =   555
         End
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   525
      Left            =   5130
      TabIndex        =   16
      Top             =   6480
      Width           =   3825
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1110
         TabIndex        =   18
         Top             =   150
         Width           =   2265
         _ExtentX        =   3995
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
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
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   3390
         TabIndex        =   19
         Top             =   120
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   90
         TabIndex        =   17
         Top             =   150
         Width           =   1095
      End
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   0
         Top             =   0
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         Filter          =   "*.txt"
      End
   End
End
Attribute VB_Name = "frmEMSS111"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME  As String = "frmEMSS111"
Private Const SCREEN_ID = "EMSS111"
Private Const TITLE_NAME = "ข้อมูลยี่ห้อเครื่องจักรกล"
Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private iMode As Enum_ScrMode
Private data As Boolean
Private BrandID As String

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
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".txt"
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

Private Sub cmdPrint1_Click()
On Error GoTo ErrHandle
Dim errCode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

 frmEMSS111p.Show vbModal

   If frmEMSS111p.SelectPrint Then
      mPrintFromEQ = frmEMSS111p.FromEQ
      mPrintToEQ = frmEMSS111p.ToEQ
      Unload frmEMSS111p

      If Not PrintReport(errCode) Then GoTo BEFORE_EXIT

   Else
      Unload frmEMSS111p
   End If
   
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
   Set clsReport = New clsRptEMSM111
   Set pVSP = frmPreview.mSVSP
   clsReport.LET_VSP = pVSP
   clsReport.FROM_EQ = mPrintFromEQ
   clsReport.TO_EQ = mPrintToEQ
   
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
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = "Text (*.txt)|*.txt"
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEX = Nothing
   Set frmEMSS111 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
Private Sub cmdBrand_id_Click()
On Error GoTo ErrHandle
Dim errCode As Long
Dim frm As frmEMSS130
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS130
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtBrand_id.Text = frm.gBrandId
      If Not LoadData Then
         txtBrand_id.Text = ""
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
   
   If Trim$(txtBrand_id.Text) = "" Then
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
   
   If Not IsNumeric(txtBrand_id.Text) Or Len(Trim$(txtBrand_id.Text)) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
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
   
   If Trim$(txtBrand_eng.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label2.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBrand_eng.SetFocus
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
Dim sBrandId As String
Dim sBrand_thai As String
Dim sBrand_eng As String
Dim sRemark As String
Dim sCheck As String
Dim sData As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String

InsertData = False

   sBrandId = Trim$(txtBrand_id.Text)
   sBrand_thai = Trim$(txtBrand_thai.Text)
   sBrand_eng = Trim$(txtBrand_eng.Text)
   sRemark = Trim$(txtRemark.Text)
   If chkActive.value = 1 Then
      sCheck = gSTATUS_OK
   Else
      sCheck = gSTATUS_CANCEL
   End If

   pSASD = gSaSc.SASDAlloc
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_NAME", sBrand_thai) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_NAME_EN", sBrand_eng) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sCheck) Then GoTo BEFORE_EXIT
   If sRemark <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   End If
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_InsEquipMake", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_ADD_FAIL, , "E1_InsEquipMake" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_InsEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "EQ_MAKE_CODE") > 0 Then
         txtBrand_id.SetFocus
      End If
      If InStr(pMsg, "EQ_MAKE_NAME") > 0 Then
         txtBrand_thai.SetFocus
      End If
      If InStr(pMsg, "EQ_MAKE_NAME_EN") > 0 Then
         txtBrand_eng.SetFocus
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
Dim sBrandId As String
Dim sBrand_thai As String
Dim sBrand_eng As String
Dim sRemark As String
Dim sCheck As String
Dim sData As String
Dim UserID As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String

UpdateData = False

   sBrandId = Trim$(txtBrand_id.Text)
   sBrand_thai = Trim$(txtBrand_thai.Text)
   sBrand_eng = Trim$(txtBrand_eng.Text)
   sRemark = Trim$(txtRemark.Text)
   If chkActive.value = 1 Then
      sCheck = gSTATUS_OK
   Else
      sCheck = gSTATUS_CANCEL
   End If

   pSASD = gSaSc.SASDAlloc
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_NAME", sBrand_thai) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_NAME_EN", sBrand_eng) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sCheck) Then GoTo BEFORE_EXIT
   If sRemark <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   End If
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_UpdEquipMake", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_EDIT_FAIL, , "E1_UpdEquipMake" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_UpdEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "EQ_MAKE_CODE") > 0 Then
         txtBrand_id.SetFocus
      End If
      If InStr(pMsg, "EQ_MAKE_NAME") > 0 Then
         txtBrand_thai.SetFocus
      End If
      If InStr(pMsg, "EQ_MAKE_NAME_EN") > 0 Then
         txtBrand_eng.SetFocus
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
Dim sBrandId As String
Dim UserID As String

DeleteData = False

   sBrandId = Trim$(txtBrand_id.Text)

   pSASD = gSaSc.SASDAlloc
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_ID", UserID) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_DelEquipMake", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_DELETE_FAIL, , "E1_DelEquipMake" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_DelEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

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
Dim frm As frmEMSS130
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS130
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtBrand_id.Text = frm.gBrandId
      If Not LoadData Then
         txtBrand_id.Text = ""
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
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdBrand_id.tag = "SEARCH"
   cmdPrint1.tag = "PRINT"
   
   Call InitForm_Style(Me, True, True, True)
   iMode = Initial
   Set mCGridEX = New CGridEX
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

   If Len(Trim$(txtBrand_id.Text)) = 3 Then
      If Not LoadData Then
         txtBrand_id.Text = ""
         Call ClearField
         mLock.UnlockUI
         txtBrand_id.SetFocus
         iMode = Initial
      Else
         iMode = Ready
      End If
   Else
      txtBrand_id.Text = ""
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

Private Sub txtBrand_eng_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtBrand_eng)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_eng_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtBrand_eng_GotFocus", gErrhandler.LastErrMsg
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

   If KeyCode = 13 Then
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
         If Len(Trim$(txtBrand_id.Text)) <> 3 Then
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
Dim sData As String
Dim sChek As String
Dim sBrandId As String

   LoadData = False
   
   sBrandId = Trim$(txtBrand_id.Text)

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipMake", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipMake" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label41.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   txtBrand_thai.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME")
   txtBrand_eng.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME_EN")
   txtRemark.Text = gSaSc.SASDGetValue(rcode, "REMARK")
   sChek = gSaSc.SASDGetValue(rcode, "STATUS")
   If sChek = gSTATUS_OK Then
      chkActive.value = 1
   Else
      chkActive.value = 0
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
         cmdBrand_id.enabled = cBoolTag(cmdBrand_id.tag)
         txtBrand_id.Locked = False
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
         cmdBrand_id.enabled = False
         If txtBrand_id.enabled And txtBrand_id.Visible Then
            mLock.UnlockUI
            txtBrand_id.SetFocus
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
         cmdBrand_id.enabled = False
         txtBrand_id.enabled = False
         If txtBrand_thai.enabled And txtBrand_thai.Visible Then
            mLock.UnlockUI
            txtBrand_thai.SetFocus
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
         cmdBrand_id.enabled = cBoolTag(cmdBrand_id.tag)
         txtBrand_id.Locked = False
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

Private Sub ClearAllData()
On Error GoTo ErrHandle

   txtBrand_thai.Text = ""
   txtBrand_eng.Text = ""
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
