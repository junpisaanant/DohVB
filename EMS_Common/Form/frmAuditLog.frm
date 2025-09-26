VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmAuditLog 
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
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   30
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10355
      TabIndex        =   4
      Top             =   6660
      Width           =   1335
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6645
      Left            =   0
      TabIndex        =   5
      Top             =   -90
      Width           =   11655
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1815
         Left            =   90
         TabIndex        =   6
         Top             =   120
         Width           =   11475
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   2505
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   975
            Width           =   3600
            _ExtentX        =   6350
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   2100
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   980
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10020
            TabIndex        =   25
            Top             =   735
            Width           =   1300
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10020
            TabIndex        =   24
            Top             =   300
            Width           =   1300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   8385
            Style           =   1  'Graphical
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   1335
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   8385
            Style           =   1  'Graphical
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   975
            Width           =   375
         End
         Begin VB.CommandButton cmdDocType 
            Caption         =   "..."
            Height          =   315
            Left            =   2100
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   1335
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2100
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin VB.ComboBox cboAuditType 
            Height          =   315
            Left            =   7260
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   285
            Width           =   2655
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1410
            TabIndex        =   2
            Top             =   285
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   2
            NoChange        =   -1  'True
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   4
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   7260
            TabIndex        =   3
            Top             =   630
            Width           =   2385
            _ExtentX        =   4207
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
         Begin EMS.SmartTextBox txtDocTypeCode 
            Height          =   315
            Left            =   1410
            TabIndex        =   1
            Top             =   1335
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            NoChange        =   -1  'True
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   0
            Left            =   1410
            TabIndex        =   13
            Top             =   630
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   2505
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   630
            Width           =   3600
            _ExtentX        =   6350
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtDocTypeName 
            Height          =   315
            Left            =   2505
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   1335
            Width           =   3600
            _ExtentX        =   6350
            _ExtentY        =   556
            NoChange        =   -1  'True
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   7260
            TabIndex        =   20
            Top             =   975
            Width           =   1095
            _ExtentX        =   1931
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
            Left            =   7260
            TabIndex        =   21
            Top             =   1335
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   1
            Left            =   1410
            TabIndex        =   33
            Top             =   975
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   900
            TabIndex        =   31
            Top             =   1020
            Width           =   435
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   6345
            TabIndex        =   23
            Top             =   1035
            Width           =   840
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   7005
            TabIndex        =   22
            Top             =   1395
            Width           =   180
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงานผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   105
            TabIndex        =   15
            Top             =   690
            Width           =   1230
         End
         Begin VB.Label lblAuditType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทการทำรายการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5640
            TabIndex        =   11
            Top             =   345
            Width           =   1545
         End
         Begin VB.Label lblDocType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   255
            TabIndex        =   9
            Top             =   1395
            Width           =   1080
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   465
            TabIndex        =   8
            Top             =   345
            Width           =   870
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6300
            TabIndex        =   7
            Top             =   690
            Width           =   885
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4545
         Left            =   90
         TabIndex        =   0
         Top             =   1980
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   8017
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmAuditLog.frx":0000
         FormatStyle(2)  =   "frmAuditLog.frx":015C
         FormatStyle(3)  =   "frmAuditLog.frx":020C
         FormatStyle(4)  =   "frmAuditLog.frx":02C0
         FormatStyle(5)  =   "frmAuditLog.frx":0398
         FormatStyle(6)  =   "frmAuditLog.frx":0450
         FormatStyle(7)  =   "frmAuditLog.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmAuditLog.frx":0550
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7950
      Top             =   6660
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      FileName        =   "15"
      Filter          =   "*.txt"
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   1350
      TabIndex        =   26
      Top             =   6540
      Width           =   6375
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   5910
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   120
         TabIndex        =   27
         Top             =   150
         Width           =   1125
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1260
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   150
         Width           =   4590
         _ExtentX        =   8096
         _ExtentY        =   556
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
   End
End
Attribute VB_Name = "frmAuditLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmAuditLog"
Private Const SCREEN_ID = "AUDIT_LOG"
Private Const TITLE_NAME = "สืบค้นประวัติการใช้งานระบบ"

Private Enum GCOL
   C_CREATE_ORG
   C_DOC_TYPE
   C_DOC_ORG_NAME
   C_DOC_NO
   C_DOC_DATE
   C_AUDIT_TYPE
   C_AUDIT_DESC
   C_CREATE_DATETIME
   C_CREATE_USER
   C_AUDIT_SYSTEM
   C_DOC_ORG_CODE
   C_BUDGET_YEAR
   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mCondition As String

Private Const CA_DOC_DATE_FROM As Integer = 0
Private Const CA_DOC_DATE_TO As Integer = 1


'###############################################
'##                                              Property                                                    ##
'###############################################


'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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
   Call mLock.Init(Me)
   
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListAuditLog Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearData
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   
   Dim lngErrCode As Long
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.InitGrid = mCGridEx
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   cls.ColumnFormat = "20|20|20|18|13|15|45|14|13|0|0"
   cls.ColumnAdjust = "0.90|0.90|0.90|0|0|0|0|0.90|0|0|0.90|0|0"
   cls.set_CONDITION = mCondition
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(lngErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode(Index), txtOrgName(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocType_Click()
On Error GoTo ErrHandle
   
   Dim frmDocType As frmAuditDocType
   
   Set frmDocType = New frmAuditDocType
   Load frmDocType
   frmDocType.Show vbModal
   
   If Not frmDocType.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtDocTypeCode.Text = frmDocType.P_DOC_TYPE_CODE
   txtDocTypeName.Text = frmDocType.P_DOC_TYPE_NAME
   
BEFORE_EXIT:
   Set frmDocType = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   
   Call SelectFileDialog(cmdDialog, txtToFile)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub cboAuditType_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAuditType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   
   If chkToFile.value = Checked Then
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
      txtToFile.Locked = False
      cmdToFile.Enabled = True
   Else
      txtToFile.Text = ""
      txtToFile.Locked = True
      cmdToFile.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   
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
   
   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change(Index As Integer)
On Error GoTo ErrHandle
   
   txtOrgName(Index).Text = ""
   mskOrgCode(Index).tag = ""
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim clsOrg As clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsOrg = New clsOrg
   If Not GetOrg_Acc(clsOrg, mskOrgCode(Index)) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode(Index).Text = clsOrg.ORG_FULLCODE
   txtOrgName(Index).Text = clsOrg.ORG_NAME
   mskOrgCode(Index).tag = clsOrg.ORG_ID
   
BEFORE_EXIT:
   Set clsOrg = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtBudgetYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtDocNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocTypeCode_Change()
On Error GoTo ErrHandle
   
   txtDocTypeName.Text = ""
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocTypeCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtDocTypeCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocTypeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtDocTypeCode.Text)) = 0 Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทเอกสาร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtDocTypeCode.SetFocus
   GoTo BEFORE_EXIT
   End If
   
   If Not ListAuditDocType Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocTypeName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDocTypeName)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocTypeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOrgName_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtOrgName(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานผู้บันทึก", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเอกสาร", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสารของหน่วยงาน", 20, jgexAlignLeft)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 18, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 13, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 45, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ทำรายการ", 14, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึกข้อมูล", 13, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "AUDIT_SYSTEM", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOC_ORG_CODE", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim obj As control
   Dim i As Integer
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.alignment = vbLeftJustify
         obj.InputStyle = eNormal
         obj.MaxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
         obj.BackColor = &HFFFFFF
         obj.DisableBackColor = &HE0E0E0
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is OptionButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CheckBox Then
         obj.TabStop = True
      End If
   Next
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtBudgetYear.InputStyle = eNumberOnly
   txtBudgetYear.MaxValue = 9999
   txtBudgetYear.alignment = vbCenter
   
   txtDocTypeCode.MaxLength = 4
   txtDocNo.MaxLength = 40
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   txtBudgetYear.tabIndex = Index
   Index = Index + 1
   mskOrgCode(0).tabIndex = Index
   Index = Index + 1
   cmdOrg(0).tabIndex = Index
   Index = Index + 1
   txtOrgName(0).tabIndex = Index
   Index = Index + 1
   mskOrgCode(1).tabIndex = Index
   Index = Index + 1
   cmdOrg(1).tabIndex = Index
   Index = Index + 1
   txtOrgName(1).tabIndex = Index
   Index = Index + 1
   txtDocTypeCode.tabIndex = Index
   Index = Index + 1
   cmdDocType.tabIndex = Index
   Index = Index + 1
   txtDocTypeName.tabIndex = Index
   Index = Index + 1
   cboAuditType.tabIndex = Index
   Index = Index + 1
   txtDocNo.tabIndex = Index
   Index = Index + 1
   mskDate(CA_DOC_DATE_FROM).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_DOC_DATE_FROM).tabIndex = Index
   Index = Index + 1
   mskDate(CA_DOC_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_DOC_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   chkToFile.tabIndex = Index
   Index = Index + 1
   txtToFile.tabIndex = Index
   Index = Index + 1
   cmdToFile.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   
   Call InitForm_Style(Me)
   
   txtBudgetYear.Text = gUser.Default_Budget_Year
   
   mskOrgCode(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.ORG_NAME
   mskOrgCode(0).tag = gUser.ORG_ID
   
   If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
      mskOrgCode(0).Enabled = True
      cmdOrg(0).Enabled = True
      
      mskOrgCode(1).Text = gConstOrgFormat
      txtOrgName(1).Text = ""
      mskOrgCode(1).tag = ""
      mskOrgCode(1).Enabled = True
      cmdOrg(1).Enabled = True
   Else
      mskOrgCode(0).Enabled = False
      cmdOrg(0).Enabled = False
      
      mskOrgCode(1).Text = Format_Org(gUser.ORG_FULLCODE)
      txtOrgName(1).Text = gUser.ORG_NAME
      mskOrgCode(1).tag = gUser.ORG_ID
      mskOrgCode(1).Enabled = False
      cmdOrg(1).Enabled = False
   End If
   
   cboAuditType.Clear
   cboAuditType.AddItem ""
   cboAuditType.AddItem "เพิ่มข้อมูล"
   cboAuditType.AddItem "แก้ไขข้อมูล"
   cboAuditType.AddItem "ลบข้อมูล"
   cboAuditType.AddItem "อนุมัติ"
   cboAuditType.AddItem "ยกเลิกรายการ/ยกเลิกอนุมัติ"
   cboAuditType.listindex = 0
   
   Call SetLocalMode
   
   SendKeys "{TAB}"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle
   
   Dim obj As control
   Dim i As Integer
   txtBudgetYear.Text = gUser.Default_Budget_Year
   
   mskOrgCode(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.ORG_NAME
   mskOrgCode(0).tag = gUser.ORG_ID
   
   If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
      mskOrgCode(0).Enabled = True
      cmdOrg(0).Enabled = True
      
      mskOrgCode(1).Text = gConstOrgFormat
      txtOrgName(1).Text = ""
      mskOrgCode(1).tag = ""
      mskOrgCode(1).Enabled = True
      cmdOrg(1).Enabled = True
   Else
      mskOrgCode(0).Enabled = False
      cmdOrg(0).Enabled = False
      
      mskOrgCode(1).Text = Format_Org(gUser.ORG_FULLCODE)
      txtOrgName(1).Text = gUser.ORG_NAME
      mskOrgCode(1).tag = gUser.ORG_ID
      mskOrgCode(1).Enabled = False
      cmdOrg(1).Enabled = False
   End If
   
   txtDocTypeCode.Text = ""
   txtDocTypeName.Text = ""
   cboAuditType.listindex = -1
   txtDocNo.Text = ""
   
   For i = 0 To mskDate.count - 1
      mskDate(i).Text = gConstMskDate
   Next i
   
'   For Each obj In Me
'      If TypeOf obj Is SmartTextBox Then
'         If obj.name = txtOrgName.name And mskOrgCode.Enabled = False Then
'            ' Do Nothing
'         Else
'            obj.Text = ""
'            obj.tag = ""
'         End If
'      ElseIf TypeOf obj Is MaskEdBox Then
'         If obj.name = mskOrgCode.name And mskOrgCode.Enabled = False Then
'            ' Do Nothing
'         Else
'            obj.Text = ClearMskEd(obj)
'            obj.tag = ""
'         End If
'      ElseIf TypeOf obj Is ComboBox Then
'         obj.listindex = -1
'      ElseIf TypeOf obj Is CheckBox Then
'         obj.value = Unchecked
'      End If
'   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEx.Rebind
   Call SetLocalMode
   
   mCondition = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function EncodeAuditType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 1
         EncodeAuditType = AUDIT_LOG_ADD
      Case 2
         EncodeAuditType = AUDIT_LOG_EDIT
      Case 3
         EncodeAuditType = AUDIT_LOG_DELETE
      Case 4
         EncodeAuditType = AUDIT_LOG_APPROVE
      Case 5
         EncodeAuditType = AUDIT_LOG_CANCEL
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeAuditType")
   Err.Raise gErrhandler.LastErrNo, "EncodeAuditType", gErrhandler.LastErrMsg
End Function

Private Function DecodeAuditType(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case 1
         DecodeAuditType = AUDIT_LOG_DELETE_DESC
      Case 2
         DecodeAuditType = AUDIT_LOG_CANCEL_DESC
      Case 3
         DecodeAuditType = AUDIT_LOG_ADD_DESC
      Case 4
         DecodeAuditType = AUDIT_LOG_EDIT_DESC
      Case 5
         DecodeAuditType = AUDIT_LOG_APPROVE_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeAuditType")
   Err.Raise gErrhandler.LastErrNo, "DecodeAuditType", gErrhandler.LastErrMsg
End Function

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle

   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
     
   If Not AccValidate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   '==== หน่วยงานผู้บันทึก
    If mskOrgCode(0).Text <> gConstOrgFormat And mskOrgCode(1).Text = gConstOrgFormat Then mskOrgCode(1).Text = mskOrgCode(0).Text
    If txtOrgName(0).Text <> "" And txtOrgName(1).Text = "" Then txtOrgName(1).Text = txtOrgName(0).Text
       
    If Not AccValidate_Org_FromTo_Ex(mskOrgCode(0), txtOrgName(0), mskOrgCode(1), txtOrgName(1), "หน่วยงานผู้บันทึก", "หน่วยงานผู้บันทึก (ถึง)", True, False, enErrType) Then
            mLock.UnlockUI
            If enErrType = ERR_TYPE_FROM Then
               If mskOrgCode(0).Visible And mskOrgCode(0).Enabled Then
                  mskOrgCode(0).SetFocus
               End If
            Else
               If mskOrgCode(1).Visible And mskOrgCode(1).Enabled Then
                  mskOrgCode(1).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
    End If
   
   If Len(txtDocTypeCode.Text) <> 0 Then
      If Not ListAuditDocType Then
         mLock.UnlockUI
         If txtDocTypeCode.Enabled Then
            txtDocTypeCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_DOC_DATE_FROM), mskDate(CA_DOC_DATE_TO), "วันที่เอกสาร (จาก)", "วันที่เอกสาร (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_DOC_DATE_FROM).Enabled Then
               mskDate(CA_DOC_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_DOC_DATE_TO).Enabled Then
               mskDate(CA_DOC_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateCondition = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      cmdPrint.Enabled = False
      chkToFile.Enabled = False
      txtToFile.Locked = True
      cmdToFile.Enabled = False
      
      chkToFile.value = Unchecked
      txtToFile.Text = ""
   Else
      cmdPrint.Enabled = True
      chkToFile.Enabled = True
      txtToFile.Locked = True
      cmdToFile.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ListAuditLog() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strAuditSystem As String
   Dim strCreateOrg As String
   Dim strBudgetYear As String
   Dim strDocTypeCode As String
   Dim strDocNo As String
   Dim strDocDateFrom As String
   Dim strDocDateTo As String
   Dim strAuditType As String
   
   ListAuditLog = False
   
   strServiceName = "Acc_LstAuditLog"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   Call SetPrintCondition

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strAuditSystem = APP_CODE
   strBudgetYear = txtBudgetYear.Text
   strDocTypeCode = txtDocTypeCode.Text
   strDocNo = txtDocNo.Text
   strDocDateFrom = DateDMY2YMD(mskDate(CA_DOC_DATE_FROM).Text)
   strDocDateTo = DateDMY2YMD(mskDate(CA_DOC_DATE_TO).Text)
   strAuditType = EncodeAuditType(cboAuditType.listindex)
   
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_SYSTEM", strAuditSystem) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CREATE_ORG_FR", Unformat_Org(mskOrgCode(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CREATE_ORG_TO", Unformat_Org(mskOrgCode(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_TYPE_CODE", strDocTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", strDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_FROM", strDocDateFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_TO", strDocDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_TYPE", strAuditType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   If lngRowCount <> 0 Then
      ReDim strData(GCOL.C_COUNT) As String
      Set cls = New clsPipeData
      
      With cls
         If Not .Init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
            GoTo BEFORE_EXIT
         End If
                              
         Call .SetValue(GCOL.C_CREATE_ORG, "CREATE_ORG")
         Call .SetValue(GCOL.C_DOC_TYPE, "DOC_TYPE")
         Call .SetValue(GCOL.C_DOC_ORG_NAME, "DOC_ORG_NAME")
         Call .SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
         Call .SetValue(GCOL.C_DOC_NO, "DOC_NO")
         Call .SetValue(GCOL.C_DOC_DATE, "DOC_DATE")
         Call .SetValue(GCOL.C_AUDIT_TYPE, "AUDIT_TYPE")
         Call .SetValue(GCOL.C_AUDIT_DESC, "AUDIT_DESC")
         Call .SetValue(GCOL.C_CREATE_DATETIME, "CREATE_DATETIME")
         Call .SetValue(GCOL.C_CREATE_USER, "CREATE_USER")
         Call .SetValue(GCOL.C_AUDIT_SYSTEM, "AUDIT_SYSTEM")

         
         For i = 1 To lngRowCount
            strData(GCOL.C_CREATE_ORG) = .GetValue(GCOL.C_CREATE_ORG)
            strData(GCOL.C_DOC_TYPE) = .GetValue(GCOL.C_DOC_TYPE)
            strData(GCOL.C_DOC_ORG_NAME) = .GetValue(GCOL.C_DOC_ORG_NAME)
            strData(GCOL.C_BUDGET_YEAR) = .GetValue(GCOL.C_BUDGET_YEAR)
            strData(GCOL.C_DOC_NO) = .GetValue(GCOL.C_DOC_NO)
            strData(GCOL.C_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_DOC_DATE))
            strData(GCOL.C_AUDIT_TYPE) = DecodeAuditType(.GetValue(GCOL.C_AUDIT_TYPE))
            strData(GCOL.C_AUDIT_DESC) = .GetValue(GCOL.C_AUDIT_DESC)
            strData(GCOL.C_CREATE_DATETIME) = ThaiDate(.GetValue(GCOL.C_CREATE_DATETIME))
            strData(GCOL.C_CREATE_USER) = .GetValue(GCOL.C_CREATE_USER)
            strData(GCOL.C_AUDIT_SYSTEM) = .GetValue(GCOL.C_AUDIT_SYSTEM)
            
            If Not mCArray.Add(strData) Then
               GoTo BEFORE_EXIT
            End If
         Next i
      End With
      
      mCGridEx.Rebind
   
   End If
   
   ListAuditLog = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListAuditLog")
   Err.Raise gErrhandler.LastErrNo, "ListAuditLog", gErrhandler.LastErrMsg
End Function

Private Function ListAuditDocType() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strAuditSystem As String
   Dim strDocTypeCode As String
   
   ListAuditDocType = False
   
   strServiceName = "Acc_LstAuditDocType"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strAuditSystem = APP_CODE
   strDocTypeCode = txtDocTypeCode.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_SYSTEM", strAuditSystem) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_TYPE_CODE", strDocTypeCode) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True, lblDocType.Caption) Then GoTo BEFORE_EXIT

   txtDocTypeCode.Text = Replace(SASDGetValue(gSaSc, lngSout, "DOC_TYPE_CODE"), "|", "")
   txtDocTypeName.Text = Replace(SASDGetValue(gSaSc, lngSout, "DOC_TYPE_NAME"), "|", "")
   
   ListAuditDocType = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListAuditDocType")
   Err.Raise gErrhandler.LastErrNo, "ListAuditDocType", gErrhandler.LastErrMsg
End Function

Private Sub SetPrintCondition()
On Error GoTo ErrHandle
   Dim pCondition As String
   Dim separateChar As String
   Dim strTemp As String

   mCondition = ""
   separateChar = ""

   If Not Trim$(txtBudgetYear.Text) = "" Then
      mCondition = mCondition & separateChar & "ปีงบประมาณ: " & txtBudgetYear.Text
      separateChar = ", "
   End If
   
  If mskOrgCode(0).Text <> gConstOrgFormat Then
       If mskOrgCode(1).Text <> gConstOrgFormat And mskOrgCode(1).Text <> mskOrgCode(0).Text Then
          mCondition = mCondition & separateChar & "หน่วยงานผู้บันทึก: " & mskOrgCode(0).Text & " ถึง " & mskOrgCode(1).Text
       Else
         mCondition = mCondition & separateChar & "หน่วยงานผู้บันทึก: " & mskOrgCode(0).Text & " " & txtOrgName(0).Text
       End If
       separateChar = ", "
   End If
   
   If Not txtDocTypeCode.Text = "" Then
      mCondition = mCondition & separateChar & "ประเภทเอกสาร: " & txtDocTypeCode.Text & " " & txtDocTypeName.Text
      separateChar = ", "
   End If
   
   If Not txtDocNo.Text = "" Then
      mCondition = mCondition & separateChar & "เลขที่เอกสาร: " & txtDocNo.Text
      separateChar = ", "
   End If
   
   If Not mskDate(0).Text = gConstMskDate Then
      mCondition = mCondition & separateChar & "วันที่เอกสาร: " & mskDate(0).Text
      If Not mskDate(1).Text = "" Then
         separateChar = " "
         mCondition = mCondition & separateChar & " ถึง " & mskDate(1).Text
      End If
      separateChar = ", "
   End If
   
   If Not cboAuditType.Text = "" Then
      mCondition = mCondition & separateChar & "ประเภทการทำรายการ: " & cboAuditType.Text
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub

