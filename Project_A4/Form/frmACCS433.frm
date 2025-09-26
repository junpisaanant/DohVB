VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS433 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7350
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11895
   Enabled         =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7350
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1755
      Left            =   30
      TabIndex        =   20
      Top             =   30
      Width           =   11685
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   6810
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   600
         Width           =   1635
      End
      Begin VB.ComboBox cboOfType 
         Height          =   315
         Left            =   1590
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   4110
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   10170
         TabIndex        =   13
         Top             =   660
         Width           =   1200
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   10170
         TabIndex        =   12
         Top             =   240
         Width           =   1200
      End
      Begin EMS.SmartTextBox txtOfName 
         Height          =   315
         Left            =   1590
         TabIndex        =   7
         Top             =   960
         Width           =   8175
         _ExtentX        =   14420
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtDeprec_ACCR 
         Height          =   315
         Index           =   0
         Left            =   1590
         TabIndex        =   8
         Top             =   1320
         Width           =   1365
         _ExtentX        =   2408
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
      Begin EMS.SmartTextBox txtDeprec_ACCR 
         Height          =   315
         Index           =   1
         Left            =   3210
         TabIndex        =   9
         Top             =   1320
         Width           =   1365
         _ExtentX        =   2408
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
      Begin EMS.SmartTextBox txtBeginCode 
         Height          =   315
         Index           =   0
         Left            =   1590
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   600
         Width           =   480
         _ExtentX        =   847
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
      Begin EMS.SmartTextBox txtEndCode 
         Height          =   315
         Index           =   0
         Left            =   2325
         TabIndex        =   3
         Top             =   600
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxLength       =   16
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
      Begin EMS.SmartTextBox txtAssetNet 
         Height          =   315
         Index           =   0
         Left            =   6810
         TabIndex        =   10
         Top             =   1320
         Width           =   1365
         _ExtentX        =   2408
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
      Begin EMS.SmartTextBox txtAssetNet 
         Height          =   315
         Index           =   1
         Left            =   8415
         TabIndex        =   11
         Top             =   1320
         Width           =   1365
         _ExtentX        =   2408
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
      Begin EMS.SmartTextBox txtBeginCode 
         Height          =   315
         Index           =   1
         Left            =   3765
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   600
         Width           =   480
         _ExtentX        =   847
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
      Begin EMS.SmartTextBox txtEndCode 
         Height          =   315
         Index           =   1
         Left            =   4545
         TabIndex        =   5
         Top             =   600
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxLength       =   16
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
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4350
         TabIndex        =   33
         Top             =   660
         Width           =   75
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3525
         TabIndex        =   32
         Top             =   660
         Width           =   180
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6180
         TabIndex        =   31
         Top             =   660
         Width           =   465
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4620
         TabIndex        =   30
         Top             =   1380
         Width           =   285
      End
      Begin VB.Label lblAssetNet 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "มูลค่าสินทรัพย์สุทธิ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5355
         TabIndex        =   29
         Top             =   1380
         Width           =   1290
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8205
         TabIndex        =   28
         Top             =   1380
         Width           =   180
      End
      Begin VB.Label lblOfNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   27
         Top             =   660
         Width           =   1200
      End
      Begin VB.Label lblOfType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   345
         TabIndex        =   26
         Top             =   300
         Width           =   1110
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2160
         TabIndex        =   25
         Top             =   660
         Width           =   75
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2985
         TabIndex        =   24
         Top             =   1380
         Width           =   180
      End
      Begin VB.Label lblDeprec 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเสื่อมสะสม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   525
         TabIndex        =   23
         Top             =   1380
         Width           =   900
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9810
         TabIndex        =   22
         Top             =   1380
         Width           =   285
      End
      Begin VB.Label lblOfName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   675
         TabIndex        =   21
         Top             =   1020
         Width           =   750
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   30
      TabIndex        =   15
      Top             =   6600
      Width           =   1200
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10485
      TabIndex        =   19
      Top             =   6600
      Width           =   1200
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   1350
      TabIndex        =   0
      Top             =   6480
      Width           =   6735
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6240
         TabIndex        =   18
         Top             =   180
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   255
         Left            =   120
         TabIndex        =   16
         Top             =   240
         Width           =   1040
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1200
         TabIndex        =   17
         Top             =   180
         Width           =   5010
         _ExtentX        =   8837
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
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8070
      Top             =   6615
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4660
      Left            =   30
      TabIndex        =   14
      Top             =   1800
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   8229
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS433.frx":0000
      FormatStyle(2)  =   "frmACCS433.frx":015C
      FormatStyle(3)  =   "frmACCS433.frx":020C
      FormatStyle(4)  =   "frmACCS433.frx":02C0
      FormatStyle(5)  =   "frmACCS433.frx":0398
      FormatStyle(6)  =   "frmACCS433.frx":0450
      FormatStyle(7)  =   "frmACCS433.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS433.frx":0550
   End
End
Attribute VB_Name = "frmACCS433"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS433"
Private Const SCREEN_ID = "ACCS433"
Private Const TITLE_NAME = "สืบค้นข้อมูลทะเบียนสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน"
Private CountAct As Long
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private Const TEXT_CBO_STATUS_FOR_USE = "ใช้งาน"
Private Const TEXT_CBO_STATUS_FOR_SELL = "จำหน่าย"
Private Const TEXT_CBO_STATUS_FOR_ALL = "ทั้งหมด"

'GRID1
Private Enum COL
      C_NO
      C_ORG_NAME
      C_OFF_EQ_NO
      C_ASSET_OFF_EQ_NAME
      C_PRICE
      C_RECIEVE_DATE
      C_OFF_EQ_USEFUL_LIFE
      C_DEPREC_VALUE
      C_DEPREC_YEAR
      C_DEPREC_ACCR
      C_ASSET_NET_VALUE
      C_ASSET_STATUS
      C_COUNT
End Enum

Private pDataOffEq() As OffEqType
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Dim blnEOF As Boolean

Private Sub cboOfType_Click()
On Error GoTo ErrHandle

   txtBeginCode(0).Text = pDataOffEq(cboOfType.listindex).Code
   txtBeginCode(1).Text = pDataOffEq(cboOfType.listindex).Code
   If cboOfType.Text = TEXT_CBO_STATUS_FOR_ALL Then
      txtEndCode(0).Text = ""
      txtEndCode(1).Text = ""
      txtBeginCode(0).Text = ""
      txtBeginCode(1).Text = ""
      txtEndCode(0).Locked = True
      txtEndCode(1).Locked = True
   Else
      txtEndCode(0).Locked = False
      txtEndCode(1).Locked = False
   End If
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SetEnable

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearField
   Call SetEnable
   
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   
   Dim mErrCode As Long
   Dim cls As clsPrintGrid
   Dim sCondition As String
   
   Set cls = New clsPrintGrid
   
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.InitGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   
   sCondition = "เงื่อนไข: "
   sCondition = IIf(Len(cboOfType.Text) > 0, "ประเภทครุภัณฑ์ " & cboOfType.Text, "")
   If Len(txtEndCode(0).Text) > 0 Then
      sCondition = sCondition & " หมายเลขครุภัณฑ์ : " & txtEndCode(0).Text & IIf(txtEndCode(1).Text <> txtEndCode(0).Text, " ถึง " & txtEndCode(1).Text, "")
   End If
   sCondition = sCondition & IIf(Len(txtOfName.Text) > 0, " ชื่อครุภัณฑ์ : " & txtOfName.Text, "")
   If Len(txtDeprec_ACCR(0).Text) > 0 Then
      sCondition = sCondition & " ค่าเสื่อมสะสม : " & txtDeprec_ACCR(0).Text & IIf(txtDeprec_ACCR(0).Text = txtDeprec_ACCR(1).Text, "", "-" & txtDeprec_ACCR(1).Text)
   End If
   If Len(txtAssetNet(0).Text) > 0 Then
      sCondition = sCondition & " มูลค่าสินทรัพย์สุทธิ : " & txtAssetNet(0).Text & IIf(txtAssetNet(0).Text = txtAssetNet(1).Text, "", "-" & txtAssetNet(1).Text)
   End If
   cls.set_CONDITION = sCondition
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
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

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   Call SetEnable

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
   If Not mLock.lockUI Then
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
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call LoadCboData
   Call SetEnable
  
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

Private Sub SetEnable()
On Error GoTo ErrHandle

   If grdData.rowCount <= 0 Then
      cmdPrint.Enabled = False
      chkToFile.value = Unchecked
      chkToFile.Enabled = False
   Else
      cmdPrint.Enabled = True
      chkToFile.Enabled = True
   End If
   
   If chkToFile.value = checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnable")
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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มคิดค่าเสื่อมราคา", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน", 3, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมประจำเดือน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมประจำปี", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมสะสม", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่าสินทรัพย์สุทธิ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   m_TotalWidth = 30
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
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
Dim sDeprecValue As String
   Set cls = New clsPipeData
   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not cboOfType.Text = TEXT_CBO_STATUS_FOR_ALL Then
      If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_TYPE_ID", pDataOffEq(cboOfType.listindex).id) Then GoTo BEFORE_EXIT
      
      If txtEndCode(0).Text <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "FROM_OFF_EQ_NO", txtBeginCode(0).Text & "-" & Trim$(txtEndCode(0).Text)) Then GoTo BEFORE_EXIT
      End If
      
      If txtEndCode(1).Text <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "TO_OFF_EQ_NO", txtBeginCode(1).Text & "-" & Trim$(txtEndCode(1).Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If txtOfName.Text <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "ASSET_OFF_EQ_NAME", txtOfName.Text) Then GoTo BEFORE_EXIT
   End If
   
   If cboStatus.Text = TEXT_CBO_STATUS_FOR_USE Then
      If Not SASDAddVar(gSaSc, pSASD, "ASSET_STATUS", A4_ASSET_STATUS_A) Then GoTo BEFORE_EXIT
   ElseIf cboStatus.Text = TEXT_CBO_STATUS_FOR_SELL Then
      If Not SASDAddVar(gSaSc, pSASD, "ASSET_STATUS", A4_ASSET_STATUS_I) Then GoTo BEFORE_EXIT
   End If
   
   If val(UnFormat_Number(txtDeprec_ACCR(0).Text)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_DEPREC_ACCR", UnFormat_Number(txtDeprec_ACCR(0).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If val(UnFormat_Number(txtDeprec_ACCR(1).Text)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_DEPREC_ACCR", UnFormat_Number(txtDeprec_ACCR(1).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If val(UnFormat_Number(txtAssetNet(0).Text)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_ASSET_NET_VALUE", UnFormat_Number(txtAssetNet(0).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If val(UnFormat_Number(txtAssetNet(1).Text)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_ASSET_NET_VALUE", UnFormat_Number(txtAssetNet(1).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "A4_SrhRegOff", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
     
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   ReDim pData(COL.C_COUNT) As String

   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_OFF_EQ_NO, "OFF_EQ_NO")
   Call cls.SetValue(COL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
   Call cls.SetValue(COL.C_PRICE, "PRICE")
   Call cls.SetValue(COL.C_RECIEVE_DATE, "RECEIVE_DATE")
   Call cls.SetValue(COL.C_OFF_EQ_USEFUL_LIFE, "OFF_EQ_USEFUL_LIFE")
   Call cls.SetValue(COL.C_DEPREC_VALUE, "DEPREC_VALUE")
   Call cls.SetValue(COL.C_DEPREC_ACCR, "DEPREC_ACCR")
   Call cls.SetValue(COL.C_ASSET_NET_VALUE, "ASSET_NET_VALUE")
   Call cls.SetValue(COL.C_ASSET_STATUS, "ASSET_STATUS")

   For i = 0 To rowCount - 1
      pData(COL.C_NO) = i + 1
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_OFF_EQ_NO) = cls.GetValue(COL.C_OFF_EQ_NO)
      pData(COL.C_ASSET_OFF_EQ_NAME) = cls.GetValue(COL.C_ASSET_OFF_EQ_NAME)
      pData(COL.C_PRICE) = Format_Number(cls.GetValue(COL.C_PRICE))
      pData(COL.C_RECIEVE_DATE) = ThaiDate(cls.GetValue(COL.C_RECIEVE_DATE))
      pData(COL.C_OFF_EQ_USEFUL_LIFE) = cls.GetValue(COL.C_OFF_EQ_USEFUL_LIFE)
      
      sDeprecValue = cls.GetValue(COL.C_DEPREC_VALUE)
      pData(COL.C_DEPREC_VALUE) = Format_Number(sDeprecValue)
      If val(sDeprecValue) = 0 Then
         pData(COL.C_DEPREC_YEAR) = "0.00"
      Else
         pData(COL.C_DEPREC_YEAR) = Format_Number(str$(val(UnFormat_Number(pData(COL.C_PRICE))) / val(pData(COL.C_OFF_EQ_USEFUL_LIFE))))
      End If
      
      pData(COL.C_DEPREC_ACCR) = Format_Number(cls.GetValue(COL.C_DEPREC_ACCR))
      pData(COL.C_ASSET_NET_VALUE) = Format_Number(cls.GetValue(COL.C_ASSET_NET_VALUE))
      pData(COL.C_ASSET_STATUS) = cls.GetValue(COL.C_ASSET_STATUS)
      If pData(COL.C_ASSET_STATUS) = A4_ASSET_STATUS_A Then
         pData(COL.C_ASSET_STATUS) = A4_ASSET_STATUS_A_DESC
      ElseIf pData(COL.C_ASSET_STATUS) = A4_ASSET_STATUS_I Then
         pData(COL.C_ASSET_STATUS) = A4_ASSET_STATUS_I_DESC
      End If
      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function



Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS433 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LoadCboData()
On Error GoTo ErrHandle

   Call LoadCboOffEqType(cboOfType, pDataOffEq, True)
   cboStatus.Clear
   cboStatus.AddItem TEXT_CBO_STATUS_FOR_USE
   cboStatus.AddItem TEXT_CBO_STATUS_FOR_SELL
   cboStatus.AddItem TEXT_CBO_STATUS_FOR_ALL
   
   cboOfType.listindex = cboOfType.ListCount - 1
   cboStatus.listindex = cboStatus.ListCount - 1

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "loadCboData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateData = False
   
   If Not AccValidate_TextBox_FromTo(txtEndCode(0), txtEndCode(1), lblOfNo.Caption & "(จาก)", lblOfNo.Caption & "(ถึง)", , , , enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(txtEndCode(0), txtEndCode(1), enErrType)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtDeprec_ACCR(0), txtDeprec_ACCR(1), lblDeprec.Caption & " (จาก)", lblDeprec.Caption & " (ถึง)", , , TextBoxStyle_Number, enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(txtDeprec_ACCR(0), txtDeprec_ACCR(1), enErrType)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtAssetNet(0), txtAssetNet(1), lblAssetNet.Caption & " (จาก)", lblAssetNet.Caption & " (ถึง)", , , TextBoxStyle_Number, enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(txtAssetNet(0), txtAssetNet(1), enErrType)
      GoTo BEFORE_EXIT
   End If
   
'   If UnFormat_Number(txtDeprec_ACCR(0).Text) <> "0.00" And UnFormat_Number(txtDeprec_ACCR(1).Text) = "0.00" Then
'      txtDeprec_ACCR(1).Text = txtDeprec_ACCR(0).Text
'   End If
'   If txtDeprec_ACCR(0).Text <> "" Then
'      If Not AccValidate_Number_FromTo(UnFormat_Number(txtDeprec_ACCR(0).Text), UnFormat_Number(txtDeprec_ACCR(1).Text), lblDeprec.Caption & "(จาก)", lblDeprec.Caption & "(ถึง)", True, True) Then
'         mLock.UnlockUI
'         If txtDeprec_ACCR(0).Enabled And txtDeprec_ACCR(0).Visible Then txtDeprec_ACCR(0).SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
'
'
'   If UnFormat_Number(txtAssetNet(0).Text) <> "0.00" And UnFormat_Number(txtAssetNet(1).Text) = "0.00" Then
'      txtAssetNet(1).Text = txtAssetNet(0).Text
'   End If
'   If txtAssetNet(0).Text <> "" Then
'      If Not AccValidate_Number_FromTo(UnFormat_Number(txtAssetNet(0).Text), UnFormat_Number(txtAssetNet(1).Text), lblAssetNet.Caption & "(จาก)", lblAssetNet.Caption & "(ถึง)", True, True) Then
'         mLock.UnlockUI
'         If txtAssetNet(0).Enabled And txtAssetNet(0).Visible Then txtAssetNet(0).SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validateData")
   Err.Raise gErrhandler.LastErrNo, "validateData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> "txtOrgName" And gUser.Org_Center = "Y" Then obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name <> "mskorg" And gUser.Org_Center = "Y" Then obj.Text = ClearMskEd(obj)
      End If
   Next
   cboOfType.listindex = cboOfType.ListCount - 1
   cboStatus.listindex = cboStatus.ListCount - 1
   
   Call ClearGrid
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
    cmdPrint.Enabled = False
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetNet_Change(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetNet_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBeginCode_Change(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBeginCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDeprec_ACCR_Change(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDeprec_ACCR_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEndCode_Change(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEndCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOfName_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOfName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

