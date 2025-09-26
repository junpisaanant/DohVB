VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmEMSS619 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7485
   ClientLeft      =   -510
   ClientTop       =   75
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   ScaleHeight     =   7485
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   615
      Left            =   1620
      TabIndex        =   36
      Top             =   6480
      Width           =   6045
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   21
         Top             =   180
         Width           =   4245
         _ExtentX        =   7488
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
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   20
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5520
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   435
      Left            =   180
      TabIndex        =   19
      Top             =   6570
      Width           =   1395
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   435
      Left            =   10095
      TabIndex        =   23
      Top             =   6570
      Width           =   1395
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "สืบค้นราคาอะไหล่ / พัสดุ"
      Height          =   6495
      Left            =   45
      TabIndex        =   24
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2475
         Left            =   90
         TabIndex        =   25
         Top             =   -15
         Width           =   11445
         Begin VB.CommandButton cmdView2 
            Caption         =   "..."
            Height          =   300
            Left            =   2610
            TabIndex        =   15
            Top             =   2085
            Width           =   330
         End
         Begin VB.CommandButton cmdOrgIDTo 
            Caption         =   "..."
            Height          =   300
            Left            =   2400
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   660
            Width           =   315
         End
         Begin VB.CommandButton cmdPartCode 
            Caption         =   "..."
            Height          =   300
            Left            =   3570
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   1380
            Width           =   315
         End
         Begin VB.CommandButton cmdF128DateTo 
            Height          =   300
            Left            =   6510
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   1740
            Width           =   375
         End
         Begin VB.CommandButton cmdF128DateFrom 
            Height          =   300
            Left            =   2820
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   1740
            Width           =   375
         End
         Begin VB.CommandButton cmdOrgID 
            Caption         =   "..."
            Height          =   300
            Left            =   2400
            Style           =   1  'Graphical
            TabIndex        =   1
            Top             =   300
            Width           =   315
         End
         Begin VB.CheckBox chkORG_CTL 
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงานภายใต้สังกัด"
            Height          =   405
            Left            =   7470
            TabIndex        =   2
            Top             =   270
            Width           =   1935
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   435
            Left            =   9900
            TabIndex        =   16
            Top             =   270
            Width           =   1395
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   435
            Left            =   9900
            TabIndex        =   17
            Top             =   765
            Width           =   1395
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   27
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   26
            Top             =   0
            Width           =   0
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2760
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   300
            Width           =   4455
            _ExtentX        =   7858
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
         Begin EMS.SmartTextBox txtPartCode 
            Height          =   315
            Left            =   1710
            TabIndex        =   7
            Top             =   1380
            Width           =   1830
            _ExtentX        =   3228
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
         Begin EMS.SmartTextBox txtPartName 
            Height          =   315
            Left            =   5400
            TabIndex        =   9
            Top             =   1380
            Width           =   4095
            _ExtentX        =   7223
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
            Left            =   1710
            TabIndex        =   5
            Top             =   1020
            Width           =   975
            _ExtentX        =   1720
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
            Left            =   5400
            TabIndex        =   6
            Top             =   1020
            Width           =   4095
            _ExtentX        =   7223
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
            Left            =   1710
            TabIndex        =   0
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskF128DateFrom 
            Height          =   300
            Left            =   1710
            TabIndex        =   10
            Top             =   1740
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskF128DateTo 
            Height          =   300
            Left            =   5400
            TabIndex        =   12
            Top             =   1740
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgNameTo 
            Height          =   315
            Left            =   2760
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   660
            Width           =   4455
            _ExtentX        =   7858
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
            Left            =   1710
            TabIndex        =   3
            Top             =   660
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPTypeCode 
            Height          =   315
            Left            =   1710
            TabIndex        =   14
            Top             =   2085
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
         Begin EMS.SmartTextBox txtPTypeName 
            Height          =   315
            Left            =   2970
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   2085
            Width           =   4455
            _ExtentX        =   7858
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
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1485
            TabIndex        =   40
            Top             =   660
            Width           =   180
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทพัสดุ"
            Height          =   195
            Left            =   510
            TabIndex        =   39
            Top             =   2085
            Width           =   1155
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   35
            Top             =   300
            Width           =   1545
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4785
            TabIndex        =   34
            Top             =   1380
            Width           =   510
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อยี่ห้อพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4485
            TabIndex        =   33
            Top             =   1020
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
            Left            =   765
            TabIndex        =   32
            Top             =   1020
            Width           =   900
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5100
            TabIndex        =   31
            Top             =   1740
            Width           =   195
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตั้งแต่วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   945
            TabIndex        =   30
            Top             =   1740
            Width           =   720
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   705
            TabIndex        =   29
            Top             =   1380
            Width           =   960
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3990
         Left            =   120
         TabIndex        =   18
         Top             =   2475
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   7038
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
         FormatStyle(1)  =   "frmEMSS619.frx":0000
         FormatStyle(2)  =   "frmEMSS619.frx":015C
         FormatStyle(3)  =   "frmEMSS619.frx":020C
         FormatStyle(4)  =   "frmEMSS619.frx":02C0
         FormatStyle(5)  =   "frmEMSS619.frx":0398
         FormatStyle(6)  =   "frmEMSS619.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS619.frx":0530
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7740
      Top             =   6570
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
Attribute VB_Name = "frmEMSS619"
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
Private Const MODULE_NAME = "frmEMSS619"
Private Const TITLE_NAME = "สืบค้นราคาอะไหล่ / พัสดุ"
Private Const SCREEN_ID = "EMSS619"
        
Private Const CONST_COL_COUNT = 21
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
Private Const CONST_F128_NO = 15
Private Const CONST_F128_DATE = 16
Private Const CONST_PRICE = 17
Private Const CONST_QUANTITY = 18
Private Const CONST_VAT_TYPE = 19
Private Const CONST_VAT_RATE = 20

                            
Private mConstMachineFormat As String
Private BUDGET_EQUIP_TYPE As String
Private Org_Code As String
Private ORG_CODE_TO As String
Private m_strPartTypeID As String
Private m_strPartTypeCode As String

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS619 = Nothing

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

Private Sub cmdF128DateFrom_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskF128DateFrom)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF128DateFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF128DateTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskF128DateTo)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF128DateTo_Click")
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

'############## Modified by Suebsak ##############
'Dim Errcode As Long
'Dim Frm As frmEMSS639
'
'Set Frm = New frmEMSS639
'   Load Frm
'   Frm.Show vbModal
'If Not Frm.SelectCancel Then
'   mskOrgCode.Text = Format_Org(Frm.gORG_CODE & Frm.gORG_SUBCODE, True)
'   txtOrgName.Text = Frm.gORG_NAME
'   ORG_ID = Frm.gORG_ID
'
'End If
'############## End of Modified by Suebsak ##############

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
   mskOrgCode.SetFocus
   Unload frm
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If

   Dim errCode As Long

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS619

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
      chkToFile.value = False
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
   
   Call InitGrid
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False

   cmdF128DateFrom.Picture = LoadResPicture("CALENDAR", 0)
   cmdF128DateTo.Picture = LoadResPicture("CALENDAR", 0)
   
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทพัสดุ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อย่อหน่วยนับ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบสั่งซื้อ / จ้าง", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ซื้อครั้งหลังสุด", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อครั้งหลังสุด", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท VAT", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "VAT", 2, jgexAlignRight)
   

   m_TotalWidth = 38
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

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
   
   Dim sPartName As String
   Dim sPartNameLike As String
   Dim sMakeName As String
   Dim sMakeNameLike As String
   
   'Modified by Suebsak
   Dim sFROM_DATE As String
   Dim sTO_DATE As String
   'End of Modified by Suebsak
   
   Dim pData() As String
   Dim i As Long, RowCnt As Long
   Dim lRows As Long, lCols As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
   Dim strTemp As String
            
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   sPartName = ReplaceStarWithPercent(Trim$(txtPartName.Text), sPartNameLike)
   sMakeName = ReplaceStarWithPercent(Trim$(txtMakeName.Text), sMakeNameLike)
   
   'Modified by Suebsak
   If Trim$(mskF128DateFrom.Text) <> gConstMskDate Then
      sFROM_DATE = DateDMY2YMD(mskF128DateFrom.Text)
   Else
      sFROM_DATE = ""
   End If
   
   If Trim$(mskF128DateTo.Text) <> gConstMskDate Then
      sTO_DATE = DateDMY2YMD(mskF128DateTo.Text)
   Else
      sTO_DATE = ""
   End If
   'End of Modified by Suebsak
      
   If chkORG_CTL.value = 1 Then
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
   
   
   If Len(Trim$(txtPartCode.Text)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "PART_CODE", txtPartCode.Text) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPartName.Text)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "PART_NAME", sPartName) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMakeCode.Text)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "MAKE_CODE", Trim$(txtMakeCode.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMakeName.Text)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "MAKE_NAME", sMakeName) Then GoTo BEFORE_EXIT
   End If
                    
   If Len(BUDGET_EQUIP_TYPE) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "PART_NAME_LIKE", sPartNameLike) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAKE_NAME_LIKE", sMakeNameLike) Then GoTo BEFORE_EXIT
         
   'Modified by Suebsak
   If sFROM_DATE <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_DATE", sFROM_DATE) Then GoTo BEFORE_EXIT
   End If
   
   If sTO_DATE <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_DATE", sTO_DATE) Then GoTo BEFORE_EXIT
   End If


   If Not CallService(gSaSc, "E6_SrhPrice", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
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
   
   ReDim pData(CONST_COL_COUNT - 1) As String
      
   For lRows = 0 To RowCnt - 1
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
      pData(CONST_F128_NO) = GetParam(sData, lCols, bEOF)
      pData(CONST_F128_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      pData(CONST_PRICE) = Format_Number(GetParam(sData, lCols, bEOF), 2, True)
      pData(CONST_QUANTITY) = Format_Number(GetParam(sData, lCols, bEOF), 0, True)
      strTemp = GetParam(sData, lCols, bEOF)
      
      If strTemp = "N" Then
         pData(CONST_VAT_TYPE) = "ไม่อยู่ในระบบ VAT"
      ElseIf strTemp = "E" Then
         pData(CONST_VAT_TYPE) = "ราคาไม่รวม VAT"
      Else
         pData(CONST_VAT_TYPE) = "ราคารวม VAT"
      End If
      
      pData(CONST_VAT_RATE) = Format_Number(GetParam(sData, lCols, bEOF), 0, True)
            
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

Private Function ValidateData() As Boolean
Dim sOrgCode As String, sOrgSubCode As String
On Error GoTo ErrHandle

   ValidateData = False
   

   
'   If Trim$(mskOrgCodeTo.Text) <> gConstOrgFormat Then
'      If Trim$(mskOrgCode.Text) = gConstOrgFormat Then
'         Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'          mLock.UnlockUI
'          mskOrgCode.SetFocus
'         GoTo BEFORE_EXIT
'      End If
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
  
   If (Trim$(txtMakeCode.Text) = "" And Trim$(txtMakeName.Text) = "" And _
       Trim$(txtPartCode.Text) = "" And Trim$(txtPartName.Text) = "" And Trim$(txtOrgName.Text) = "" And _
       Trim$(mskF128DateFrom.Text) = gConstMskDate And Trim$(mskF128DateTo.Text) = gConstMskDate And _
       Trim$(txtPTypeName.Text) = "") Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CheckOrgFromTo(mskOrgCode.Text, mskOrgCodeTo.Text, " รหัสศูนย์เครื่องจักรกล ", " รหัสศูนย์เครื่องจักรกล (ถึง) ") Then
      mLock.UnlockUI
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   'Modified by Suebsak
   
   If Not Validate_Date(mskF128DateFrom.Text, , , Label2.Caption, , False) Then
      mLock.UnlockUI
      mskF128DateFrom.SetFocus
      GoTo BEFORE_EXIT
   End If

   
   If (Trim$(mskF128DateTo.Text) <> gConstMskDate) And (Trim$(mskF128DateFrom.Text) = gConstMskDate) Then
      Call MsgBox(GetMsg(Missing_Data, Label2.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskF128DateFrom.SetFocus
      GoTo BEFORE_EXIT
   ElseIf (Trim$(mskF128DateTo.Text) <> gConstMskDate) And (Trim$(mskF128DateTo.Text) <> gConstMskDate) Then
      If Not Validate_Date(mskF128DateTo.Text, , , "วันที่ถึง", , False) Then
         mLock.UnlockUI
         mskF128DateTo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   'End of Modified by Suebsak
   
'   If mskF128DateFrom.Text <> gConstMskDate Then
'      If Not Validate_Date_MaskEd(mskF128DateFrom, "วันที่ พ. 1-28", True) Then
'         mLock.UnlockUI
'         mskF128DateFrom.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
'
'   If mskF128DateTo.Text <> gConstMskDate Then
'      If Not Validate_Date_MaskEd(mskF128DateTo, "วันที่ถึง", True) Then
'         mLock.UnlockUI
'         mskF128DateTo.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   If Not CheckDateFromTo(mskF128DateFrom.Text, mskF128DateTo.Text, "วันที่ พ. 1-28", "วันที่ถึง") Then
      mLock.UnlockUI
      If mskF128DateFrom.Enabled Then
         mskF128DateFrom.SetFocus
      End If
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


Private Sub mskF128DateFrom_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskF128DateFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskF128DateFrom_GotFocus()
On Error GoTo ErrHandle
   If Trim$(mskF128DateFrom.Text) <> gConstMskDate Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskF128DateFrom)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskF128DateFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskF128DateTo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskF128DateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskF128DateTo_GotFocus()
On Error GoTo ErrHandle
   If Trim$(mskF128DateTo.Text) <> gConstMskDate Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskF128DateTo)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskF128DateTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgName.Text = ""
   Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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
      If Not Validate_Org(mskOrgCode, , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgCode.SetFocus: GoTo BEFORE_EXIT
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
   Dim sCode As String
   Dim pData() As String
   Dim i As Long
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

   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT

   If txt.Name = mskOrgCode.Name Then
      Org_Code = gSaSc.SASDGetValue(rcode, "ORG_CODE") & gSaSc.SASDGetValue(rcode, "ORG_SUBCODE")
      txtOrgName.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")
   ElseIf txt.Name = mskOrgCodeTo.Name Then
      ORG_CODE_TO = gSaSc.SASDGetValue(rcode, "ORG_CODE") & gSaSc.SASDGetValue(rcode, "ORG_SUBCODE")
      txtOrgNameTo.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")
   End If
   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   
   chkORG_CTL.value = False
   mskF128DateFrom = gConstMskDate
   mskF128DateTo = gConstMskDate
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI
   mskOrgCodeTo.Text = "___-__"
   txtOrgNameTo.Text = ""
   mskOrgCode.Text = "___-__"
   txtOrgName.Text = "'"
   mskOrgCode.SetFocus
   
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub



Private Sub mskOrgCodeTo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
 
   txtOrgNameTo.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCodeTo)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
      If Not Validate_Org(mskOrgCodeTo, , "รหัสศูนย์เครื่องจักรกล (ถึง)") Then mLock.UnlockUI: mskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCodeTo, txtOrgNameTo, "รหัสศูนย์เครื่องจักรกล (ถึง)") Then mLock.UnlockUI: mskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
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

   Call ClearGrid
   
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

Private Sub txtMakeCode_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtMakeCode.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtMakeCode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_GotFocus")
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

   Call ClearGrid
   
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

Private Sub txtMakeName_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtMakeName.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtMakeName)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_GotFocus")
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

   Call ClearGrid
   
   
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

Private Sub txtPartCode_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtPartCode.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtPartCode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_GotFocus")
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

   Call ClearGrid
   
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

Private Sub txtPartName_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtPartName.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtPartName)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtPTypeCode_Change()
On Error GoTo ErrHandle
   txtPTypeName.Text = ""
   Call ClearGrid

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
   sCode = txtPTypeCode.Text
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
Private Function ClearGrid()
On Error GoTo ErrHandle
   
   If mArray.ItemCount <= 1 Then GoTo BEFORE_EXIT
   
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

