VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS363 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   7110
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   11670
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   120
         TabIndex        =   18
         Top             =   6540
         Width           =   1455
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   22
         Top             =   6540
         Width           =   1335
      End
      Begin VB.Frame fraExport 
         BackColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   1680
         TabIndex        =   33
         Top             =   6375
         Width           =   6765
         Begin VB.CommandButton cmdExport 
            Caption         =   "..."
            Height          =   315
            Left            =   6300
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   180
            Width           =   375
         End
         Begin VB.CheckBox chkToFile 
            BackColor       =   &H00FFFFFF&
            Caption         =   "นำลง File :"
            Height          =   255
            Left            =   120
            TabIndex        =   19
            Top             =   240
            Width           =   1035
         End
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1320
            TabIndex        =   20
            Top             =   180
            Width           =   4890
            _ExtentX        =   8625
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
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   4380
         Left            =   90
         TabIndex        =   31
         Top             =   2100
         Width           =   11460
         Begin GridEX20.GridEX grdEX 
            Height          =   4185
            Left            =   60
            TabIndex        =   32
            Top             =   90
            Width           =   11340
            _ExtentX        =   20003
            _ExtentY        =   7382
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmACCS363.frx":0000
            FormatStyle(2)  =   "frmACCS363.frx":015C
            FormatStyle(3)  =   "frmACCS363.frx":020C
            FormatStyle(4)  =   "frmACCS363.frx":02C0
            FormatStyle(5)  =   "frmACCS363.frx":0398
            FormatStyle(6)  =   "frmACCS363.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmACCS363.frx":0530
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "สืบค้นทะเบียนคุมเช็ค"
         Height          =   1965
         Left            =   150
         TabIndex        =   24
         Top             =   150
         Width           =   11355
         Begin VB.ComboBox cboBookBank 
            Height          =   315
            Left            =   1230
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   1440
            Width           =   3915
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   8760
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   1410
            Width           =   1245
         End
         Begin VB.ComboBox cboChequeStep 
            Height          =   315
            Left            =   6090
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   1410
            Width           =   1605
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   1995
            TabIndex        =   1
            Top             =   300
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   9135
            Picture         =   "frmACCS363.frx":0708
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   690
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   7275
            Picture         =   "frmACCS363.frx":0E08
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   690
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9780
            TabIndex        =   16
            Top             =   315
            Width           =   1335
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9780
            TabIndex        =   17
            Top             =   810
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2415
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   315
            Width           =   4965
            _ExtentX        =   8758
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin MSMask.MaskEdBox mskOrgId 
            Height          =   315
            Left            =   1230
            TabIndex        =   0
            Top             =   300
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   6090
            TabIndex        =   5
            Top             =   690
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   7950
            TabIndex        =   7
            Top             =   690
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtReqNo 
            Height          =   315
            Index           =   0
            Left            =   1230
            TabIndex        =   9
            Top             =   1050
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtReqNo 
            Height          =   315
            Index           =   1
            Left            =   3555
            TabIndex        =   10
            Top             =   1050
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtChequeNo 
            Height          =   315
            Index           =   0
            Left            =   1230
            TabIndex        =   3
            Top             =   690
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   8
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
         Begin EMS.SmartTextBox txtChequeNo 
            Height          =   315
            Index           =   1
            Left            =   3540
            TabIndex        =   4
            Top             =   690
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   8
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
         Begin EMS.SmartTextBox txtChequeAmt 
            Height          =   315
            Index           =   1
            Left            =   7950
            TabIndex        =   12
            Top             =   1050
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtChequeAmt 
            Height          =   315
            Index           =   0
            Left            =   6090
            TabIndex        =   11
            Top             =   1050
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin VB.Label lblBookBank 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บัญชีธนาคาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   39
            Top             =   1500
            Width           =   900
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "   สถานะเช็ค"
            Height          =   195
            Left            =   7695
            TabIndex        =   38
            Top             =   1470
            Width           =   885
         End
         Begin VB.Label lblAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5205
            TabIndex        =   37
            Top             =   1080
            Width           =   825
         End
         Begin VB.Label lblAmtTo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7515
            TabIndex        =   36
            Top             =   1080
            Width           =   375
         End
         Begin VB.Label lblChequeNo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เช็ค"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   35
            Top             =   720
            Width           =   825
         End
         Begin VB.Label lblChequeNoTo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงเลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2865
            TabIndex        =   34
            Top             =   720
            Width           =   615
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นตอน "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5130
            TabIndex        =   30
            Top             =   1470
            Width           =   840
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   390
            TabIndex        =   29
            Top             =   360
            Width           =   720
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   7440
            TabIndex        =   28
            Top             =   720
            Width           =   420
         End
         Begin VB.Label lblChequeDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เช็ค "
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5220
            TabIndex        =   27
            Top             =   720
            Width           =   810
         End
         Begin VB.Label lblReqNo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ฎีกา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   285
            TabIndex        =   26
            Top             =   1080
            Width           =   825
         End
         Begin VB.Label lblReqNoTo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงเลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2835
            TabIndex        =   25
            Top             =   1080
            Width           =   645
         End
      End
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   9120
         Top             =   6540
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         Filter          =   "*.txt"
      End
   End
End
Attribute VB_Name = "frmACCS363"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS363"
Private Const SCREEN_ID = "ACCS363"
Private Const TITLE_NAME = "สืบค้นข้อมูลในทะเบียนคุมเช็ค"
Private CountAct As Long
Private Const FilterPic = "Text (*.txt)|*.txt"
Private Const CBO_CHEQUE_STEP_LAST_INDEX = 4
Private Const CBO_STATUS_FIRST_INDEX = 0
Private Const CBO_STATUS_LAST_INDEX = 2

Private Const CA_INDEX_FROM As Integer = 0
Private Const CA_INDEX_TO As Integer = 1

Private Enum COL
   CHEQUE_NO = 0
   CHEQUE_DATE
   PAYEE
   REQ_NO
   CHEQUE_AMT
   SIGN_DATE
   PAY_DATE
   CASHED_DATE
   CHEQUE_STATUS
   CHEQUE_STEP
   SAP_R3_NO
   CANCEL_DATE
   COL_COUNT
End Enum

Private mORG_ID As String
Private mCHEQUE_NO_FROM As String
Private mCHEQUE_NO_TO As String
Private mCHEQUE_DATE_FROM As String
Private mCHEQUE_DATE_TO As String
Private mREQ_NO_FROM As String
Private mREQ_NO_TO As String
Private mCHEQUE_AMT_FROM As String
Private mCHEQUE_AMT_TO As String
Private mCHEQUE_STEP As String
Private mStatus As String
Private mBookBankId As String

Private sCode As String

Private mClsOrg As clsOrg
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCArray_BookBank As CgrdArray

Dim blnEOF As Boolean

Private Sub cboChequeStep_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call SetLoadFrame(False, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboChequeStep_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call SetLoadFrame(False, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      Call SetLoadFrame(True, True)
'      cmdExport(6).Enabled = True
'      txtToFile.Locked = False
'      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      Call SetLoadFrame(True, False)
'      cmdExport(6).Enabled = False
'      txtToFile.Text = ""
'      txtToFile.Locked = True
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim AmtFrom As Long
   Dim AmtTo As Long
   Dim Tmplong As Long
   Dim enErrType As Enum_ErrorType
   
   ValidateData = False
   
   If Not AccValidate_Org_Ex(mskOrgId, txtOrgName, lblOrg.Caption, True, mClsOrg) Then
      mLock.UnlockUI
      If mskOrgId.Visible = True And mskOrgId.Enabled = True Then
         mskOrgId.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      mskOrgId.Text = mClsOrg.ORG_FULLCODE
      txtOrgName.Text = mClsOrg.ORG_NAME
   End If
     
   If Not AccValidate_Lengh(txtChequeNo(CA_INDEX_FROM).Text, "เลขที่เช็ค (จาก) ", 7, 8, False, True) Then
      mLock.UnlockUI
      If txtChequeNo(CA_INDEX_FROM).Enabled Then
         txtChequeNo(CA_INDEX_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtChequeNo(CA_INDEX_TO).Text, "เลขที่เช็ค (ถึง) ", 7, 8, False, True) Then
      mLock.UnlockUI
      If txtChequeNo(CA_INDEX_TO).Enabled Then
         txtChequeNo(CA_INDEX_TO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtChequeNo(CA_INDEX_FROM), txtChequeNo(CA_INDEX_TO), lblChequeNo.Caption & " (จาก)", lblChequeNo.Caption & " (ถึง)", False, False, TextBoxStyle_String, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtChequeNo(CA_INDEX_FROM).Enabled Then
               txtChequeNo(CA_INDEX_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If txtChequeNo(CA_INDEX_TO).Enabled Then
               txtChequeNo(CA_INDEX_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_INDEX_FROM), mskDate(CA_INDEX_TO), "วันที่เช็ค (จาก)", "วันที่เช็ค (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_INDEX_FROM).Enabled Then
               mskDate(CA_INDEX_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_INDEX_TO).Enabled Then
               mskDate(CA_INDEX_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_TextBox_FromTo(txtReqNo(CA_INDEX_FROM), txtReqNo(CA_INDEX_TO), lblReqNo.Caption & " (จาก)", lblReqNo.Caption & " (ถึง)", False, False, TextBoxStyle_String, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtReqNo(CA_INDEX_FROM).Enabled Then
               txtReqNo(CA_INDEX_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If txtReqNo(CA_INDEX_TO).Enabled Then
               txtReqNo(CA_INDEX_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtChequeAmt(CA_INDEX_FROM), txtChequeAmt(CA_INDEX_TO), lblAmt & "(จาก)", lblAmt & "(ถึง)", , , TextBoxStyle_Number) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtChequeAmt(CA_INDEX_FROM).Enabled Then
               txtChequeAmt(CA_INDEX_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If txtChequeAmt(CA_INDEX_TO).Enabled Then
               txtChequeAmt(CA_INDEX_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate.Item(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Item(Index).Enabled Then mskDate.Item(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   Call SetLoadFrame(False, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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

Private Sub cmdExport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   Call OnCmdOrgClick(mskOrgId, txtOrgName, mClsOrg)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   
   Dim mErrCode As Long
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEx
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   cls.set_CONDITION = "หน่วยงาน : " & mClsOrg.ORG_FULLCODE & " " & mClsOrg.ORG_NAME & _
                        IIf(Len(Trim$(txtChequeNo(0).Text)) <> 0, " เลขที่เช็ค : " & txtChequeNo(0).Text, "") & _
                        IIf(txtChequeNo(0).Text <> txtChequeNo(1).Text, " - " & txtChequeNo(1).Text, "") & _
                        IIf(mskDate(0).Text <> gConstMskDate, " วันที่เช็ค : " & mskDate(0).Text, "") & _
                        IIf(mskDate(1).Text <> mskDate(0).Text, " - " & mskDate(1).Text, "") & _
                        IIf(Len(Trim$(txtReqNo(0).Text)) <> 0, " เลขที่ฎีกา : " & txtReqNo(0).Text, "") & _
                        IIf(txtReqNo(0).Text <> txtReqNo(1).Text, " - " & txtReqNo(1).Text, "") & _
                        IIf(Len(Trim$(txtChequeAmt(0).Text)) <> 0, " จำนวนเงิน : " & txtChequeAmt(0).Text, "") & _
                        IIf(txtChequeAmt(0).Text <> txtChequeAmt(1).Text, " - " & txtChequeAmt(1).Text, "") & _
                        IIf(cboChequeStep.Text <> "", " ขั้นตอน : " & cboChequeStep.Text, "") & _
                        IIf(cboStatus.Text <> "", " สถานะเช็ค : " & cboStatus.Text, "")
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then
      Call ClearGrid
      GoTo BEFORE_EXIT:
   End If
   
   If Not LoadData() Then
      Call ClearData
      Call ClearControlPrint
   Else
      mLock.UnlockUI
      mCGridEx.Grid.SetFocus
      cmdPrint.Enabled = True
'      chkToFile.value = False
'      txtToFile.Text = ""
'      txtToFile.Locked = True
'      fraExport.Enabled = True
      Call SetLoadFrame(True, False)

'      Call ClearData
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
  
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
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Set mClsOrg = New clsOrg
   Me.tag = SCREEN_ID
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
      mskOrgId.Enabled = True
      cmdFind.Enabled = True
   Else
      mskOrgId.Enabled = False
      cmdFind.Enabled = False
   End If

   
   mClsOrg.ORG_ID = gUser.ORG_ID
   mskOrgId.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   txtOrgName.Enabled = False
   Call ClearData
   Call ClearControlPrint
   Call LoadComboData
   
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)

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

Private Sub DoExit()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdEX, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สั่งจ่าย", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ฎีกา", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ลงนาม", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จ่ายเช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เบิกเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ ขจ.05", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ยกเลิก", 3, jgexAlignCenter)
   
   m_TotalWidth = 30
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.COL_COUNT)
   Call mCGridEx.InitObject(grdEX, mCArray, , False)
     
   Call AddData
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadComboData(Optional isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle


   LoadComboData = False
      Call LoadCboBookBank(cboBookBank, mCArray_BookBank, "", mskOrgId.tag, True, isShowMsg)
      'sBookBankID = mCArray_BookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)

   LoadComboData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub AddData()

   cboChequeStep.AddItem ("จัดทำเช็ค")
   cboChequeStep.AddItem ("ลงนาม")
   cboChequeStep.AddItem ("จ่ายเช็ค")
   cboChequeStep.AddItem ("ขึ้นเงินแล้ว")
   cboChequeStep.AddItem ("ทั้งหมด")
   
   cboChequeStep.listindex = CBO_CHEQUE_STEP_LAST_INDEX
   
   cboStatus.AddItem ("ปกติ")
   cboStatus.AddItem ("ยกเลิก")
   cboStatus.AddItem ("ทั้งหมด")
   
   cboStatus.listindex = CBO_STATUS_LAST_INDEX
   
   mskOrgId.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgName.Text = gUser.ORG_NAME

End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

   LoadData = False
   mCArray.Clear
      
   'get data
   If Not Trim$(txtChequeNo(CA_INDEX_FROM).Text) = "" Then mCHEQUE_NO_FROM = txtChequeNo(CA_INDEX_FROM).Text
   
   If Not Trim$(txtChequeNo(CA_INDEX_TO).Text) = "" Then mCHEQUE_NO_TO = txtChequeNo(CA_INDEX_TO).Text
   
   mCHEQUE_DATE_FROM = DateDMY2YMD(mskDate(0).Text)
   
   mCHEQUE_DATE_TO = DateDMY2YMD(mskDate(1).Text)
   
   If Not Trim$(txtChequeAmt(CA_INDEX_FROM).Text) = "" Then mCHEQUE_AMT_FROM = UnFormat_Number(txtChequeAmt(CA_INDEX_FROM).Text)
   If Not Trim$(txtChequeAmt(CA_INDEX_TO).Text) = "" Then mCHEQUE_AMT_TO = UnFormat_Number(txtChequeAmt(CA_INDEX_TO).Text)
   If Not Trim$(txtReqNo(CA_INDEX_FROM).Text) = "" Then mREQ_NO_FROM = txtReqNo(CA_INDEX_FROM).Text
   If Not Trim$(txtReqNo(CA_INDEX_TO).Text) = "" Then mREQ_NO_TO = txtReqNo(CA_INDEX_TO).Text
   
   mCHEQUE_STEP = cboChequeStep.listindex + 1
   
   If cboStatus.listindex = 0 Then
      mStatus = "Y"
   ElseIf cboStatus.listindex = 1 Then
      mStatus = "N"
   Else
      mStatus = ""
   End If
   
   mBookBankId = mCArray_BookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_FROM", mCHEQUE_NO_FROM) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_TO", mCHEQUE_NO_TO) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_FROM", mCHEQUE_DATE_FROM) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_TO", mCHEQUE_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO_FROM", mREQ_NO_FROM) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO_TO", mREQ_NO_TO) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_AMT_FROM", mCHEQUE_AMT_FROM) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_AMT_TO", mCHEQUE_AMT_TO) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_STEP", mCHEQUE_STEP) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", mStatus) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mBookBankId) Then: GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A3_SrhCheque", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
      sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
      
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT
   
   If mCArray.ItemCount > 0 Then: mCArray.Clear
      
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   rowCount = val(sData)
   
   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.COL_COUNT, rcode) Then GoTo BEFORE_EXIT
      
   ReDim pData(COL.COL_COUNT - 1) As String
   
   Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(COL.PAYEE, "PAYEE")
   Call cls.SetValue(COL.REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(COL.SIGN_DATE, "SIGN_DATE")
   Call cls.SetValue(COL.PAY_DATE, "PAY_DATE")
   Call cls.SetValue(COL.CHEQUE_STATUS, "CHEQUE_STATUS")
   Call cls.SetValue(COL.CHEQUE_STEP, "CHEQUE_STEP")
   Call cls.SetValue(COL.CASHED_DATE, "CASHED_DATE")
   Call cls.SetValue(COL.SAP_R3_NO, "SAP_R3_NO")
   Call cls.SetValue(COL.CANCEL_DATE, "CANCEL_DATE")

   For i = 0 To rowCount - 1
          pData(COL.CHEQUE_NO) = cls.GetValue(COL.CHEQUE_NO)
          pData(COL.CHEQUE_DATE) = ThaiDate(cls.GetValue(COL.CHEQUE_DATE))
          pData(COL.PAYEE) = cls.GetValue(COL.PAYEE)
          pData(COL.REQ_NO) = cls.GetValue(COL.REQ_NO)
          pData(COL.CHEQUE_AMT) = Format_Number(cls.GetValue(COL.CHEQUE_AMT))
          pData(COL.SIGN_DATE) = ThaiDate(cls.GetValue(COL.SIGN_DATE))
          pData(COL.PAY_DATE) = ThaiDate(cls.GetValue(COL.PAY_DATE))
          pData(COL.CHEQUE_STATUS) = cls.GetValue(COL.CHEQUE_STATUS)
          pData(COL.CHEQUE_STEP) = cls.GetValue(COL.CHEQUE_STEP)
          pData(COL.CASHED_DATE) = ThaiDate(cls.GetValue(COL.CASHED_DATE))
          pData(COL.SAP_R3_NO) = cls.GetValue(COL.SAP_R3_NO)
          pData(COL.CANCEL_DATE) = ThaiDate(cls.GetValue(COL.CANCEL_DATE))
          mCArray.Add pData
   Next i
   
   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmACCS363 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       If (TypeOf obj Is MaskEdBox) Then
           obj.Text = ClearMskEd(obj)
       End If
       
   Next obj
   
   Call ClearGrid
   Call ClearData
   Call ClearControlPrint
   
   If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
      mskOrgId.Enabled = True
      cmdFind.Enabled = True
   Else
      mskOrgId.Text = Format_Org(gUser.ORG_FULLCODE)
      txtOrgName.Text = gUser.ORG_NAME
      mskOrgId.Enabled = False
      cmdFind.Enabled = False
   End If
   
   mLock.UnlockUI
   If mskOrgId.Enabled Then
      mskOrgId.SetFocus
   End If
   cboChequeStep.listindex = CBO_CHEQUE_STEP_LAST_INDEX
   cboStatus.listindex = CBO_STATUS_LAST_INDEX
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearControlPrint()
   
   cmdPrint.Enabled = False
'   cmdExport(6).Enabled = False
'   chkToFile.value = False
'   txtToFile.Text = ""
'   txtToFile.Locked = True
'   fraExport.Enabled = False
   Call SetLoadFrame(False, False)
End Sub

Private Sub ClearData()

   If Not mORG_ID = "" Then mORG_ID = ""
   If Not mCHEQUE_NO_FROM = "" Then mCHEQUE_NO_FROM = ""
   If Not mCHEQUE_NO_TO = "" Then mCHEQUE_NO_TO = ""
   If Not mCHEQUE_DATE_FROM = "" Then mCHEQUE_DATE_FROM = ""
   If Not mCHEQUE_DATE_TO = "" Then mCHEQUE_DATE_TO = ""
   If Not mREQ_NO_FROM = "" Then mREQ_NO_FROM = ""
   If Not mREQ_NO_TO = "" Then mREQ_NO_TO = ""
   If Not mCHEQUE_AMT_FROM = "" Then mCHEQUE_AMT_FROM = ""
   If Not mCHEQUE_AMT_TO = "" Then mCHEQUE_AMT_TO = ""
   If Not mStatus = "" Then mStatus = ""

End Sub

Private Sub txtHiglight_GotFocus(txtbx As SmartTextBox)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call SetHighLightTextBox(txtbx)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtHiglight_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call SetLoadFrame(False, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call SetHighLightMaskEdBox(mskDate(Index))

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgId_Change()
On Error GoTo ErrHandle
   txtOrgName.Text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   'txtToFile.Text = ""
   cmdPrint.Enabled = False
   'chkToFile.value = False
   Call SetLoadFrame(False, False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgId_GotFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call SetHighLightMaskEdBox(mskOrgId)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgId_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not Trim$(mskOrgId) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrgId) Then
         mskOrgId.Text = mClsOrg.ORG_FULLCODE
         txtOrgName.Text = mClsOrg.ORG_NAME
      Else
         mskOrgId.Text = gConstOrgFormat
         mLock.UnlockUI
         mskOrgId.SetFocus
      End If
   End If
   Call LoadComboData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetLoadFrame(pEnable As Boolean, pCheck As Boolean)
   chkToFile.Enabled = pEnable
   If Not pEnable Then
      chkToFile.value = pEnable
   End If
   cmdExport.Enabled = pCheck
   txtToFile.Locked = Not pCheck
   If pCheck Then
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      txtToFile.Text = ""
   End If
End Sub


Private Sub ClearGrid()
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
End Sub

Private Sub txtChequeAmt_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call SetLoadFrame(False, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNo_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call SetLoadFrame(False, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call SetLoadFrame(False, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


