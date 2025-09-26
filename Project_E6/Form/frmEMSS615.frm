VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmEMSS615 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7470
   ClientLeft      =   450
   ClientTop       =   765
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   ScaleHeight     =   7470
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1620
      TabIndex        =   29
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   16
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5430
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1260
         TabIndex        =   17
         Top             =   180
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
         Locked          =   -1  'True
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
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   435
      Left            =   180
      TabIndex        =   15
      Top             =   6600
      Width           =   1395
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   435
      Left            =   10095
      TabIndex        =   19
      Top             =   6600
      Width           =   1395
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "สืบค้นทะเบียนพัสดุ"
      Height          =   6495
      Left            =   45
      TabIndex        =   21
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2100
         Left            =   90
         TabIndex        =   22
         Top             =   60
         Width           =   11460
         Begin VB.CommandButton cmdOrgIDTo 
            Caption         =   "..."
            Height          =   300
            Left            =   2595
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   615
            Width           =   330
         End
         Begin VB.CommandButton cmdView2 
            Caption         =   "..."
            Height          =   300
            Left            =   2775
            TabIndex        =   11
            Top             =   1680
            Width           =   330
         End
         Begin VB.CommandButton cmdPartCode 
            Caption         =   "..."
            Height          =   300
            Left            =   3945
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   1320
            Width           =   330
         End
         Begin VB.CommandButton cmdOrgID 
            Caption         =   "..."
            Height          =   300
            Left            =   2595
            Style           =   1  'Graphical
            TabIndex        =   1
            Top             =   270
            Width           =   330
         End
         Begin VB.CheckBox chkOrgOption 
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงานภายใต้สังกัด"
            Height          =   315
            Left            =   7320
            TabIndex        =   2
            Top             =   255
            Width           =   1935
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   24
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   23
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   405
            Left            =   9780
            TabIndex        =   13
            Top             =   735
            Width           =   1395
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   405
            Left            =   9780
            TabIndex        =   12
            Top             =   255
            Width           =   1395
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2985
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   255
            Width           =   4110
            _ExtentX        =   7250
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
         Begin EMS.SmartTextBox txtPartName 
            Height          =   315
            Left            =   5370
            TabIndex        =   9
            Top             =   1320
            Width           =   3975
            _ExtentX        =   7011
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
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   1875
            TabIndex        =   5
            Top             =   960
            Width           =   885
            _ExtentX        =   1561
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
         Begin EMS.SmartTextBox txtMakeName 
            Height          =   315
            Left            =   5370
            TabIndex        =   6
            Top             =   960
            Width           =   3975
            _ExtentX        =   7011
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Left            =   1875
            TabIndex        =   0
            Top             =   270
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPartCode 
            Height          =   315
            Left            =   1875
            TabIndex        =   7
            Top             =   1320
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtPTypeCode 
            Height          =   315
            Left            =   1875
            TabIndex        =   10
            Top             =   1680
            Width           =   870
            _ExtentX        =   1535
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtOrgNameTo 
            Height          =   315
            Left            =   2985
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   615
            Width           =   4110
            _ExtentX        =   7250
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
         Begin MSMask.MaskEdBox mskOrgCodeTo 
            Height          =   300
            Left            =   1875
            TabIndex        =   3
            Top             =   615
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPTypeName 
            Height          =   315
            Left            =   3165
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   1680
            Width           =   4110
            _ExtentX        =   7250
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
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   210
            TabIndex        =   34
            Top             =   270
            Width           =   1575
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1605
            TabIndex        =   33
            Top             =   630
            Width           =   180
         End
         Begin VB.Label Label6 
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทพัสดุ"
            Height          =   255
            Left            =   570
            TabIndex        =   32
            Top             =   1680
            Width           =   1215
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4815
            TabIndex        =   28
            Top             =   1320
            Width           =   510
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อยี่ห้อพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4515
            TabIndex        =   27
            Top             =   960
            Width           =   810
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   885
            TabIndex        =   26
            Top             =   1005
            Width           =   900
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   825
            TabIndex        =   25
            Top             =   1320
            Width           =   960
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4275
         Left            =   90
         TabIndex        =   14
         Top             =   2190
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   7541
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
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
         FormatStyle(1)  =   "frmEMSS615.frx":0000
         FormatStyle(2)  =   "frmEMSS615.frx":015C
         FormatStyle(3)  =   "frmEMSS615.frx":020C
         FormatStyle(4)  =   "frmEMSS615.frx":02C0
         FormatStyle(5)  =   "frmEMSS615.frx":0398
         FormatStyle(6)  =   "frmEMSS615.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS615.frx":0530
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7680
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS615"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
  
Private mLock As clsLockUI
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mClsReport As ClsReport

Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long

Private Const MODULE_NAME = "frmEMSS615"
Private Const TITLE_NAME = "สืบค้นทะเบียนพัสดุ"
Private Const SCREEN_ID = "EMSS615"

Private Const CONST_COL_COUNT = 19
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_PART_ID = 3
Private Const CONST_PART_CODE = 4
Private Const CONST_PART_NAME = 5
Private Const CONST_PART_TYPE_ID = 6
Private Const CONST_PART_TYPE_CODE = 7
Private Const CONST_PART_TYPE_NAME = 8
Private Const CONST_UNIT_ID = 9
Private Const CONST_UNIT_CODE = 10
Private Const CONST_UNIT_NAME = 11
Private Const CONST_MAKE_ID = 12
Private Const CONST_MAKE_CODE = 13
Private Const CONST_MAKE_NAME = 14
Private Const CONST_STOCK = 15
Private Const CONST_F128_DATE = 16
Private Const CONST_PRICE = 17
Private Const CONST_PRICE_NOVAT = 18

Private mConstMachineFormat As String
Private BUDGET_EQUIP_TYPE As String
Private PART_CODE As String
Private Org_Code As String
Private ORG_CODE_TO As String
Private m_strPartTypeID As String
Private m_strPartTypeCode As String

Private Sub chkORGOption_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkOrgOption_Click")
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
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgIDTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS640
   Dim sData As String

   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      ORG_CODE_TO = frm.gORG_ID
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrgCodeTo.Text = Format_OrgAddress(sData)
      txtOrgNameTo.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   mskOrgCodeTo.SetFocus
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgIDTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPartCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS632
   Dim sData As String

   Set frm = New frmEMSS632
   frm.lMAKE_CODE = Trim$(txtMakeCode.Text)
   Load frm
   frm.Show vbModal
   
   If Len(frm.PartCode) > 0 Then
      txtPartCode.Text = frm.PartCode
   End If
   
   mLock.UnlockUI
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPartCode_Click")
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

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS615 = Nothing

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

Private Sub cmdOrgID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS640
   Dim sData As String

   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      Org_Code = frm.gORG_ID
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrgCode.Text = Format_OrgAddress(sData)
      txtOrgName.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   mskOrgCode.SetFocus
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If

   Dim errCode As Long

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS615

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

'   If chkToFile.value = CHK_TRUE Then
'      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
'         GoTo BEFORE_EXIT
'      End If
'   End If

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

   Screen.MousePointer = vbHourglass
   
   If Not ValidateData Then
      mArray.Clear
      mGridEX.Rebind
      GoTo BEFORE_EXIT
   End If

   If Not Loaddata Then
      mArray.Clear
      mGridEX.Rebind
      cmdPrint.Enabled = False
      chkToFile.value = False
      Frame3.Enabled = False
   Else
      cmdToFile.Enabled = False
      cmdPrint.Enabled = True
      Frame3.Enabled = True
      mLock.UnlockUI
      grdData.SetFocus
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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

'   Call SelectFile
'   DoEvents
'   frmMain.cStatusBar1.FormNo = SCREEN_ID
'   frmMain.lblScreenName.Caption = TITLE_NAME
   
   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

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
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      txtToFile.Locked = True
      chkToFile.value = Unchecked
      cmdToFile.Enabled = False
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

Private Sub cmdView2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   frmEMSS628.Show vbModal

   If frmEMSS628.Choose Then
      txtPTypeCode.Text = frmEMSS628.TypeCode
      txtPTypeName.Text = frmEMSS628.TypeName
   End If

   Call Unload(frmEMSS628)
   Set frmEMSS628 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView2_Click")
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

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      'ในเงินทุน
      'mskPartCode.Mask = gConstMachineMask9
      mConstMachineFormat = gConstMachineFormat9
   Else
      ' นอกเงินทุน
      'mskPartCode.Mask = gConstMachineMask8
      mConstMachineFormat = gConstMachineFormat8
   End If
   
   Call InitGrid
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   mskOrgCode.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.Org_Name
   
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

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_NAME", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ซื้อครั้งหลังสุด", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อครั้งหลังสุด", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อครั้งหลังสุดไม่รวม VAT", 3, jgexAlignRight)
      
   m_TotalWidth = 22

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
    grdData.Columns(1).Width = 1095
    grdData.Columns(2).Width = 1380
    grdData.Columns(3).Width = 2640
    grdData.Columns(4).Width = 1170
    grdData.Columns(5).Width = 2205
    grdData.Columns(6).Width = 5235
    grdData.Columns(7).Width = 1680
    grdData.Columns(8).Width = 1965
    grdData.Columns(9).Width = 3285
    grdData.Columns(10).Width = 1125
    grdData.Columns(11).Width = 1410
    grdData.Columns(12).Width = 1425
    grdData.Columns(13).Width = 1185
    grdData.Columns(14).Width = 1470
    grdData.Columns(15).Width = 3150
    grdData.Columns(16).Width = 1875
    grdData.Columns(17).Width = 1485
    grdData.Columns(18).Width = 1890
    grdData.Columns(19).Width = 2280
   
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , True)


   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function Loaddata() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   
   Dim sMakeCode As String
   Dim sMakeName As String, sMakeName_like As String
   Dim sPartCode As String
   Dim sPartName As String, sPartName_like As String
   
   Dim pData() As String
   Dim i As Long, RowCnt As Long
   Dim lRows As Long, lCols As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
            
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then Call MsgBox("SASD Clear Fail", vbExclamation, "Error"): GoTo BEFORE_EXIT
   
   sMakeCode = Trim$(txtMakeCode.Text)
   sPartCode = txtPartCode.Text
   sMakeName = ReplaceStarWithPercent(Trim$(txtMakeName.Text), sMakeName_like)
   sPartName = ReplaceStarWithPercent(Trim$(txtPartName.Text), sPartName_like)
   
   If chkORGOption.value = 1 Then
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", gSTATUS_OK) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", gSTATUS_CANCEL) Then GoTo BEFORE_EXIT
   End If
   
   Org_Code = Replace(mskOrgCode.Text, "-", "")
   ORG_CODE_TO = Replace(mskOrgCodeTo.Text, "-", "")
   
   If Trim$(txtOrgName.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", Org_Code) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOrgNameTo.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", ORG_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtPTypeCode.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "PART_TYPE_CODE", txtPTypeCode.Text) Then GoTo BEFORE_EXIT
   End If
   
   If Len(sMakeCode) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "MAKE_CODE", sMakeCode) Then GoTo BEFORE_EXIT
   End If
   
   If Len(sMakeName) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "MAKE_NAME", sMakeName) Then GoTo BEFORE_EXIT
   End If
      
   If Len(sPartCode) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "PART_CODE", sPartCode) Then GoTo BEFORE_EXIT
   End If
   
   If Len(sPartName) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "PART_NAME", sPartName) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "MAKE_NAME_LIKE", sMakeName_like) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_NAME_LIKE", sPartName_like) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E6_SrhInventory", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then
      blnFlagOverLimitRows = True
   ElseIf val(sData) = RET_INVALID_PRECONDITION Then
      MsgBox "ไม่สามารถแสดงข้อมูลได้ เนื่องจาก" & vbNewLine & "สืบค้นได้เฉพาะศูนย์เครื่องจักรกลภายใต้สายบังคับบัญชา" & vbNewLine & "และศูนย์เครื่องจักรกลตนเองเท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION
   ElseIf Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   mArray.Clear
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCnt = val(sData)
   
   
   For lRows = 0 To RowCnt - 1
      ReDim pData(CONST_COL_COUNT - 1) As String
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)

      pData(CONST_ORG_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_ORG_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_ORG_NAME) = GetParam(sData, lCols, bEOF)
      pData(CONST_PART_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_PART_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_PART_NAME) = GetParam(sData, lCols, bEOF)
      pData(CONST_PART_TYPE_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_PART_TYPE_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_PART_TYPE_NAME) = GetParam(sData, lCols, bEOF)
      pData(CONST_UNIT_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_UNIT_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_UNIT_NAME) = GetParam(sData, lCols, bEOF)
      pData(CONST_MAKE_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_MAKE_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_MAKE_NAME) = GetParam(sData, lCols, bEOF)
      'pData(CONST_STOCK) = GetParam(sData, lCols, bEOF)
      pData(CONST_STOCK) = Format(GetParam(sData, lCols, bEOF), "#,##0")
      pData(CONST_F128_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      pData(CONST_PRICE) = Format_Number(GetParam(sData, lCols, bEOF), 2, True)
      pData(CONST_PRICE_NOVAT) = Format_Number(GetParam(sData, lCols, bEOF), 2, True)
      
      mArray.Add pData
      If bEOF Then Exit For
   Next lRows
      
   mGridEX.Rebind
   
   Loaddata = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub mskPartCode_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskPartCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   txtOrgName.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskOrgCode.Name Then
            obj.Text = gConstOrgFormat
         ElseIf obj.Name = mskOrgCodeTo.Name Then
            obj.Text = gConstOrgFormat
         End If
      End If
   Next
   
   chkORGOption.value = False
   mskOrgCode.Text = gConstOrgFormat
   txtOrgName.Text = ""
   txtPartCode.Text = ""
   txtPartName.Text = ""
   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI
   mskOrgCode.SetFocus

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub


Private Function ValidateData() As Boolean
Dim sOrgCode As String, sOrgSubCode As String

On Error GoTo ErrHandle

   ValidateData = False

'   If (Trim$(txtMakeCode.Text) = "" And Trim$(txtMakeName.Text) = "" And _
'       Trim$(txtPartCode.Text) = "" And Trim$(txtPartName.Text) = "" And Trim$(txtOrgName.Text) = "" And _
'       Trim$(txtOrgNameTo.Text) = "" And Trim$(txtPTypeName.Text) = "") Then
'      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      mskOrgCode.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
   If txtOrgName.Text = "" Then
      If mskOrgCode.Text <> gConstOrgFormat Then
         Call SplitOrg_Code(mskOrgCode.Text, sOrgCode, sOrgSubCode)
         mskOrgCode.Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(mskOrgCode, True, "รหัสศูนย์เครื่องจักรกล จาก") Then
            mLock.UnlockUI
            If mskOrgCode.Enabled Then mskOrgCode.SetFocus
               GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(mskOrgCode, "รหัสศูนย์เครื่องจักรกล จาก", txtOrgName) Then
               mLock.UnlockUI
               If mskOrgCode.Enabled Then mskOrgCode.SetFocus
                  GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If


   If txtOrgNameTo.Text = "" Then
      If mskOrgCodeTo.Text <> gConstOrgFormat Then
         Call SplitOrg_Code(mskOrgCodeTo.Text, sOrgCode, sOrgSubCode)
         mskOrgCodeTo.Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(mskOrgCodeTo, True, "รหัสศูนย์เครื่องจักรกล ถึง") Then
            mLock.UnlockUI
            If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus
               GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(mskOrgCodeTo, "รหัสศูนย์เครื่องจักรกล ถึง", txtOrgNameTo) Then
               mLock.UnlockUI
               If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus
                  GoTo BEFORE_EXIT
            End If
         End If
      ElseIf mskOrgCode.Text <> gConstOrgFormat Then
         mskOrgCodeTo.Text = mskOrgCode.Text
         If Not GetOrg_ID(mskOrgCodeTo, "รหัสศูนย์เครื่องจักรกล ถึง", txtOrgNameTo) Then
            mLock.UnlockUI
            If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus
               GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If txtPTypeName.Text = "" Then
      If txtPTypeCode.Text <> "" Then
         If Not GetPartType() Then
            mLock.UnlockUI
            If txtPTypeCode.Enabled Then txtPTypeCode.SetFocus
               GoTo BEFORE_EXIT
         End If
      End If
   End If
         


'   If Trim$(txtOrgNameTo.Text) = "" Then
'      If Right$(mskOrgCodeTo.Text, 2) = "__" Then mskOrgCode.Text = Mid$(mskOrgCodeTo.Text, 1, 3) & "-00"
'      If Not Validate_Org(mskOrgCodeTo, , "รหัสศูนย์เครื่องจักรกล (ถึง)") Then mLock.UnlockUI: mskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
'      ORG_CODE_TO = Replace(mskOrgCodeTo.Text, "-", "")
'   End If
   
   
'   If Trim$(mskOrgCodeTo.Text) <> gConstOrgFormat Then
'      If Trim$(mskOrgCode.Text) = gConstOrgFormat Then
'         Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'          mLock.UnlockUI
'          mskOrgCode.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   If (Trim$(txtMakeCode.Text) = "" And Trim$(txtMakeName.Text) = "" And _
      Trim$(txtPartCode.Text) = "" And Trim$(txtPartName.Text) = "" And Trim$(txtOrgName.Text) = "" And _
      Trim$(txtOrgNameTo.Text) = "" And Trim$(txtPTypeName.Text) = "") Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   
   If Not modUtil.CheckOrgFromTo(mskOrgCode.Text, mskOrgCodeTo.Text, " รหัสศูนย์เครื่องจักรกล ", " รหัสศูนย์เครื่องจักรกล (ถึง) ") Then
      mLock.UnlockUI
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgCode = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgCode, , "ศูย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCode, txtOrgName, "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgCode.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String
   LoadDataOrg = False

   sDataOrg = Format_OrgAddress(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetOrg", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetOrg" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT
   
   If txt.Name = mskOrgCode.Name Then
      Org_Code = gSaSc.SASDGetValue(rcode, "ORG_CODE") & gSaSc.SASDGetValue(rcode, "ORG_SUBCODE")
   ElseIf txt.Name = mskOrgCodeTo.Name Then
      ORG_CODE_TO = gSaSc.SASDGetValue(rcode, "ORG_CODE") & gSaSc.SASDGetValue(rcode, "ORG_SUBCODE")
   End If
   
   txtName.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Sub mskOrgCodeTo_Change()
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   
   txtOrgNameTo.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_GotFocus()
On Error GoTo ErrHandle
 Call SetHighLightMaskEdBox(mskOrgCode)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskOrgCodeTo_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrgCodeTo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgCodeTo = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgCodeTo, , "ถึง") Then mLock.UnlockUI: mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCodeTo, txtOrgNameTo, "ถึง") Then mLock.UnlockUI: mskOrgCode.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDesc As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSaSc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSaSc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSaSc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSaSc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSaSc, rcode, "STATUS")
pData(10) = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtDesc.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function


Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPTypeCode_Change()
On Error GoTo ErrHandle

   txtPTypeName.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtPTypeCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPTypeCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtPTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Len(txtPTypeCode.Text) <> 2 Then
         GoTo BEFORE_EXIT
      End If
      'If Not Validate_Org(mskOrgCodeTo, , "ถึง") Then mLock.UnlockUI: mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not GetPartType() Then mLock.UnlockUI: txtPTypeCode.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Function GetPartType() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String

   GetPartType = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtPTypeCode.Text)
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "PART_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E6_GetPartType", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   m_strPartTypeID = gSaSc.SASDGetValue(lngOutCode, "PART_TYPE_ID[0]")
   m_strPartTypeCode = gSaSc.SASDGetValue(lngOutCode, "PART_TYPE_CODE[0]")
   txtPTypeName.Text = gSaSc.SASDGetValue(lngOutCode, "PART_TYPE_NAME[0]")
   

   GetPartType = True

   Call gSaSc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPartType")
   Err.Raise gErrhandler.LastErrNo, "GetPartType", gErrhandler.LastErrMsg
End Function
