VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS166 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7380
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15120
   ForeColor       =   &H00FFFFFF&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   17626.02
   ScaleMode       =   0  'User
   ScaleWidth      =   49236.92
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin EMS.SmartTextBox txtSumAccs166 
      Height          =   315
      Left            =   8400
      TabIndex        =   34
      TabStop         =   0   'False
      Top             =   5760
      Width           =   1830
      _ExtentX        =   3228
      _ExtentY        =   556
      Alignment       =   1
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
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   5
      Top             =   6420
      Width           =   1320
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   6420
      Width           =   1320
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7920
      Top             =   6405
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6465
      Left            =   0
      TabIndex        =   6
      Top             =   -90
      Width           =   11700
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1845
         Left            =   90
         TabIndex        =   9
         Top             =   150
         Width           =   11535
         Begin VB.ComboBox cboStage 
            Height          =   315
            Left            =   6240
            Style           =   2  'Dropdown List
            TabIndex        =   39
            Top             =   240
            Width           =   2025
         End
         Begin EMS.ComboSelect cboExpTo 
            Height          =   315
            Left            =   6240
            TabIndex        =   28
            Top             =   1320
            Width           =   3885
            _ExtentX        =   6853
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.ComboSelect cboExpFr 
            Height          =   315
            Left            =   6240
            TabIndex        =   38
            Top             =   960
            Width           =   3885
            _ExtentX        =   6853
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtYearAccs166 
            Height          =   315
            Left            =   1200
            TabIndex        =   36
            Top             =   240
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtAmtFr 
            Height          =   315
            Left            =   6240
            TabIndex        =   32
            Top             =   600
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   2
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
         Begin VB.CommandButton cmdFindOrgName2 
            Caption         =   "..."
            Height          =   315
            Left            =   1950
            TabIndex        =   15
            Top             =   1320
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10200
            TabIndex        =   14
            Top             =   640
            Width           =   1215
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10200
            TabIndex        =   13
            Top             =   240
            Width           =   1215
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   2370
            Picture         =   "frmACCS166.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   600
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrgName1 
            Caption         =   "..."
            Height          =   315
            Left            =   1950
            TabIndex        =   11
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   4560
            Picture         =   "frmACCS166.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   10
            Top             =   600
            Width           =   375
         End
         Begin MSMask.MaskEdBox MskOrg2Accs166 
            Height          =   315
            Left            =   1200
            TabIndex        =   16
            Top             =   1320
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrg2Accs166 
            Height          =   315
            Left            =   2370
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   1320
            Width           =   2805
            _ExtentX        =   4948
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
         Begin EMS.SmartTextBox txtOrgAccs166 
            Height          =   315
            Left            =   2370
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   960
            Width           =   2805
            _ExtentX        =   4948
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
         Begin MSMask.MaskEdBox MskOrgAccs166 
            Height          =   315
            Left            =   1200
            TabIndex        =   19
            Top             =   960
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   0
            Left            =   1200
            TabIndex        =   20
            Top             =   600
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   1
            Left            =   3390
            TabIndex        =   21
            Top             =   600
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAmtTo 
            Height          =   315
            Left            =   8280
            TabIndex        =   33
            Top             =   600
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   2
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
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   270
            TabIndex        =   37
            Top             =   300
            Width           =   870
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   7980
            TabIndex        =   31
            Top             =   660
            Width           =   180
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เป็นรายการ"
            Height          =   195
            Left            =   5340
            TabIndex        =   30
            Top             =   1380
            Width           =   840
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จากรายการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5370
            TabIndex        =   29
            Top             =   1020
            Width           =   810
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   450
            TabIndex        =   27
            Top             =   1020
            Width           =   690
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   960
            TabIndex        =   26
            Top             =   1380
            Width           =   180
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ถัวจ่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   360
            TabIndex        =   25
            Top             =   660
            Width           =   780
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3090
            TabIndex        =   24
            Top             =   660
            Width           =   180
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5415
            TabIndex        =   23
            Top             =   660
            Width           =   765
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นตอน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5655
            TabIndex        =   22
            Top             =   300
            Width           =   525
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H8000000C&
         Height          =   3740
         Left            =   90
         TabIndex        =   7
         Top             =   2000
         Width           =   11520
         Begin GridEX20.GridEX grdEX 
            Height          =   3660
            Left            =   0
            TabIndex        =   8
            Top             =   40
            Width           =   11505
            _ExtentX        =   20294
            _ExtentY        =   6456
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
            FormatStyle(1)  =   "frmACCS166.frx":0E00
            FormatStyle(2)  =   "frmACCS166.frx":0F5C
            FormatStyle(3)  =   "frmACCS166.frx":100C
            FormatStyle(4)  =   "frmACCS166.frx":10C0
            FormatStyle(5)  =   "frmACCS166.frx":1198
            FormatStyle(6)  =   "frmACCS166.frx":1250
            ImageCount      =   0
            PrinterProperties=   "frmACCS166.frx":1330
         End
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รวมจำนวนเงินที่อนุมัติถัวจ่าย"
         Height          =   195
         Left            =   6315
         TabIndex        =   35
         Top             =   5910
         Width           =   2040
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   1443
      TabIndex        =   0
      Top             =   6330
      Width           =   6495
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   90
         TabIndex        =   2
         Top             =   180
         Width           =   1005
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   5970
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1160
         TabIndex        =   3
         Top             =   150
         Width           =   4770
         _ExtentX        =   8414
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
End
Attribute VB_Name = "frmACCS166"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS166"
Private Const SCREEN_ID = "ACCS166"
Private Const TITLE_NAME = "สืบค้นข้อมูลการถัวจ่ายเงินงบประมาณ"
Private CountAct As Long
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode As Long
Private EXP As clsExpense
Private EXP_Fr As clsExpense
Private EXP_To As clsExpense

Private SCREEN_NO As String
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCondition As String
Dim blnEOF As Boolean

Dim tmSum As Double
Private iMode As Enum_ScrMode

Private Enum COL
   Org_Name
   TRANSFER_DATE
   FROM_EXP_NAME
   TO_EXP_NAME
   TRANSFER_AMT
   APPROVE_AMT
   STAGE_DESC
   Remark
   ORG_FULLCODE
   count
End Enum

Private Sub Init_Grid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdEX, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ถัวจ่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จากรายการ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เป็นรายการ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ขอ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่อนุมัติ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignLeft)
   
   m_TotalWidth = 21
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdEX, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

Dim obj As control

   txtAmtFr.text = ""
   txtAmtTo.text = ""
   txtToFile.text = ""
   Mskdate(0).text = gConstMskDate
   Mskdate(1).text = gConstMskDate
   cboExpFr.listindex = -1
   cboExpTo.listindex = -1
   txtSumAccs166.text = ""
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs166.text = gConstOrgFormat
      MskOrgAccs166.tag = ""
      txtOrgAccs166.text = ""
      MskOrg2Accs166.text = gConstOrgFormat
      MskOrg2Accs166.tag = ""
      txtOrg2Accs166.text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   iMode = Initial
   If grdEX.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(iMode)
   
   mCondition = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function Validate() As Boolean
On Error GoTo ErrHandle

Validate = False

   If Not AccValidate_Lengh(txtYearAccs166.text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      txtYearAccs166.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_OrgCode_FromTo(MskOrgAccs166, MskOrg2Accs166, txtOrgAccs166, txtOrg2Accs166, True, True, "หน่วยงาน จาก", "หน่วยงาน ถึง") Then
      mLock.UnlockUI
      MskOrgAccs166.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Mskdate(1).text = gConstMskDate Then Mskdate(1).text = Mskdate(0).text
   
    If Mskdate(0).text = gConstMskDate And Mskdate(1).text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ช่วงวันที่ถัวจ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Mskdate(0).SetFocus
      GoTo BEFORE_EXIT
    End If

   If Not AccValidate_Date_FromTo(Mskdate(0).text, Mskdate(1).text, " วันที่บันทึก ", " วันที่ถึง ") Then
      mLock.UnlockUI
      Mskdate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If GetBudgetYear(Mskdate(0).text) <> GetBudgetYear(Mskdate(1).text) Or GetBudgetYear(Mskdate(0).text) <> txtYearAccs166.text Or GetBudgetYear(Mskdate(1).text) <> txtYearAccs166.text Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ช่วงวันที่ถัวจ่าย", "[ต้องอยู่ในปีงบประมาณเดียวกัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Mskdate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number_FromTo(txtAmtFr.text, txtAmtTo.text, "จำนวนเงินเริ่ม", "จำนวนเงินถึง") Then
       mLock.UnlockUI
      txtAmtFr.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtAmtTo.text = "" Then txtAmtTo.text = txtAmtFr.text
   
Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(COL.count) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sDATE_FROM As String
   Dim sDATE_TO As String
   Dim sOption As String
   Dim sTOption As String
   
   Dim sOrgFrom As String
   Dim sOrgTo As String
   Dim bFirstDetail As Boolean
   Dim sOldType As String
   Dim sStage As String
   Dim sTotal As Double
   Dim tmpi As Integer
   
   LoadData = False

   mCArray.Clear
   
   Call SetPrintCondition
   
   sDATE_FROM = Trim$(Mskdate(0).text)
   sDATE_TO = Trim$(Mskdate(1).text)
   sOrgFrom = Trim$(MskOrgAccs166.tag)
   sOrgTo = Trim$(MskOrg2Accs166.tag)
   
   Dim sExpID As String
   Dim sExp2ID As String
   
   If cboExpFr.text <> "" Then
   tmpi = cboExpFr.value
   sExpID = EXP_Fr.EXP_ID(tmpi)
   End If
   
   If cboExpTo.text <> "" Then
   tmpi = cboExpTo.value
   sExp2ID = EXP_To.EXP_ID(tmpi)
   End If
        
   Select Case cboStage.listindex
    Case 1: sOption = "D"
    Case 2: sOption = "S"
    Case 3: sOption = "A"
    Case 4: sOption = "C"
    Case Else
        sOption = ""
   End Select
          
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim(txtYearAccs166.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Unformat_Org(MskOrgAccs166.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(MskOrg2Accs166.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_DATE_FR", DateDMY2YMD(sDATE_FROM)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_DATE_TO", DateDMY2YMD(sDATE_TO)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STAGE", sOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_EXP_ID", sExpID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_EXP_ID", sExp2ID) Then GoTo BEFORE_EXIT
   If txtAmtFr.text <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_AMT_FR", Unformat_Money(txtAmtFr.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_AMT_TO", Unformat_Money(txtAmtTo.text)) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.CallService(gSaSc, "A1_SrhTransferMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.Org_Name, "ORG_NAME")
   Call cls.SetValue(COL.TRANSFER_DATE, "TRANSFER_DATE ")
   Call cls.SetValue(COL.FROM_EXP_NAME, "FROM_EXP_NAME")
   Call cls.SetValue(COL.TO_EXP_NAME, "TO_EXP_NAME")
   Call cls.SetValue(COL.TRANSFER_AMT, "TRANSFER_AMT")
   Call cls.SetValue(COL.APPROVE_AMT, "APPROVE_AMT")
   Call cls.SetValue(COL.STAGE_DESC, "STAGE_DESC")
   Call cls.SetValue(COL.Remark, "REMARK")
    
   For i = 0 To Rowcount - 1
      pData(COL.Org_Name) = cls.GetValue(COL.Org_Name)
      pData(COL.FROM_EXP_NAME) = cls.GetValue(COL.FROM_EXP_NAME)
      pData(COL.TO_EXP_NAME) = cls.GetValue(COL.TO_EXP_NAME)
      pData(COL.TRANSFER_DATE) = ThaiDate(cls.GetValue(COL.TRANSFER_DATE))
      pData(COL.STAGE_DESC) = cls.GetValue(COL.STAGE_DESC)
      pData(COL.Remark) = cls.GetValue(COL.Remark)
      pData(COL.TRANSFER_AMT) = Format_Money(cls.GetValue(COL.TRANSFER_AMT))
      
     sTotal = cls.GetValue(COL.APPROVE_AMT)
     tmSum = tmSum + sTotal
     pData(COL.APPROVE_AMT) = Format_Money(str(sTotal))

     mCArray.Add pData
   Next i


   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdFindOrgName_Click(Index As Integer)
On Error GoTo ErrHandle
Call OnCmdOrgClick(MskOrg2Accs166, txtOrg2Accs166)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cboExpFr_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboExpFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExpTo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboExpTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStage_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboStage_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If chkToFile.value = CHECKED Then
      cmdToFile.Enabled = True

      txtToFile.Locked = False
      txtToFile.text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.text = ""
      txtToFile.Locked = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   Err.Raise gErrhandler.LastErrNo, "chkToFile_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(Mskdate.Item(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
If Mskdate.Item(Index).Enabled Then Mskdate.Item(Index).SetFocus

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
   Call ClearGrid
   If txtYearAccs166.Enabled = True Then txtYearAccs166.SetFocus Else: Mskdate(0).SetFocus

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

Private Sub cmdFindOrgName1_Click()
On Error GoTo ErrHandle
Call OnCmdOrgClick(MskOrgAccs166, txtOrgAccs166)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFindOrgName2_Click()
On Error GoTo ErrHandle
Call OnCmdOrgClick(MskOrg2Accs166, txtOrg2Accs166)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   cls.set_CONDITION = mCondition
   cls.ColumnFormat = "5|3|5|5|3|3|3|4"
   cls.ColumnAdjust = "0.9|0|0.9|0.9|0|0|0|0.9"
  
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hWnd, True)
  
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
   tmSum = 0
   
   If Not Validate Then GoTo BEFORE_EXIT
   
   If Not LoadData Then
      iMode = Initial
      mLock.UnlockUI
      If MskOrgAccs166.Visible And MskOrgAccs166.Enabled Then MskOrgAccs166.SetFocus
   Else
      iMode = Ready
      mLock.UnlockUI
      If grdEX.Visible And grdEX.Enabled Then grdEX.SetFocus
   End If
   
   txtSumAccs166.text = Format_Money(str(tmSum))
   
   Call setModePrint(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdSearch_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   
   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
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

Private Sub setModePrint(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case Mode
      Case Initial
         cmdPrint.Visible = True
         cmdPrint.Enabled = False
         chkToFile.value = UNCHECKED
         chkToFile.Enabled = False
         txtToFile.text = ""
         txtToFile.Locked = True
         cmdToFile.Enabled = False
         
      Case Ready
         cmdPrint.Visible = True
         cmdPrint.Enabled = True
         chkToFile.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setModePrint")
   Err.Raise gErrhandler.LastErrNo, "setModePrint", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
txtSumAccs166.text = ""
If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Mskdate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(Mskdate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Mskdate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg2Accs166_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   txtSumAccs166.text = ""
   txtOrg2Accs166.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg2Accs166_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg2Accs166_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrg2Accs166)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg2Accs166_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs166_Change()

On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   txtSumAccs166.text = ""
   txtOrgAccs166.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs166_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs166_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrgAccs166)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs166_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs166_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
      If Not GetOrg_Acc(cls, MskOrgAccs166) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgAccs166.text = cls.Org_Name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs166_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg2Accs166_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
      If Not GetOrg_Acc(cls, MskOrg2Accs166) Then
         GoTo BEFORE_EXIT
   End If
   txtOrg2Accs166.text = cls.Org_Name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg2Accs166_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYearAccs166.TabIndex = Index
   Index = Index + 1
   Mskdate(0).TabIndex = Index
   Index = Index + 1
   cmdCalen(0).TabIndex = Index
   Index = Index + 1
   Mskdate(1).TabIndex = Index
   Index = Index + 1
   cmdCalen(1).TabIndex = Index
   Index = Index + 1
   MskOrgAccs166.TabIndex = Index
   Index = Index + 1
   cmdFindOrgName1.TabIndex = Index
   Index = Index + 1
   MskOrg2Accs166.TabIndex = Index
   Index = Index + 1
   cmdFindOrgName2.TabIndex = Index
   Index = Index + 1
   cboStage.TabIndex = Index
   Index = Index + 1
   txtAmtFr.TabIndex = Index
   Index = Index + 1
   txtAmtTo.TabIndex = Index
   Index = Index + 1
   cboExpFr.TabIndex = Index
   Index = Index + 1
   cboExpTo.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdEX.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
   Index = Index + 1
   chkToFile.TabIndex = Index
   Index = Index + 1
   txtToFile.TabIndex = Index
   Index = Index + 1
   cmdToFile.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   SCREEN_NO = "ACCM102"
   Me.tag = SCREEN_NO
   
   Call InitForm_Style(Me, True, True)
   Call Init_Grid
   Call SetTabIndex
   
   
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   iMode = Initial
   Call setModePrint(iMode)
   
   MskOrgAccs166.text = Format_Org(gUser.ORG_FULLCODE)
   MskOrgAccs166.tag = gUser.ORG_ID
   txtOrgAccs166.text = gUser.Org_Name

   MskOrg2Accs166.text = Format_Org(gUser.ORG_FULLCODE)
   MskOrg2Accs166.tag = gUser.ORG_ID
   txtOrg2Accs166.text = gUser.Org_Name
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs166.Enabled = True
      cmdFindOrgName1.Enabled = True
   Else
      MskOrgAccs166.Enabled = False
      cmdFindOrgName1.Enabled = False
   End If
   
    If gUser.ORG_CENTER = "Y" Then
      MskOrg2Accs166.Enabled = True
      cmdFindOrgName2.Enabled = True
   Else
      MskOrg2Accs166.Enabled = False
      cmdFindOrgName2.Enabled = False
   End If
   
   cboStage.Clear
   cboStage.AddItem ("ทั้งหมด")
   cboStage.AddItem ("ร่าง")
   cboStage.AddItem ("ส่งส่วนกลาง")
   cboStage.AddItem ("อนุมัติถัวจ่ายแล้ว")
   cboStage.AddItem ("ไม่อนุมัติให้ถัวจ่าย")
   cboStage.listindex = 0
   
   Set EXP_Fr = New clsExpense
   Call EXP_Fr.init("", gUser.Default_Budget_Year, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, ""))) '
   Call EXP_Fr.LoadData_CboExpenseName(cboExpFr, False)
   
   Set EXP_To = New clsExpense
   Call EXP_To.init("", gUser.Default_Budget_Year, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, ""))) '
   Call EXP_To.LoadData_CboExpenseName(cboExpTo, False)
   
BEFORE_EXIT:
   If Not mLock.UnlockUI Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock.UnlockUI Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmtFr_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
txtSumAccs166.text = ""
If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAmtFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmtFr_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAmtFr)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmtFr_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmtTo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
txtSumAccs166.text = ""
If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAmtTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmtTo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAmtTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmtTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccs166_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
         txtSumAccs166.text = ""
         If mCArray.ItemCount > 0 Then
               mCArray.Clear
               mCGridEX.Rebind
         End If
         Call setModePrint(Initial)
         
         mCondition = ""
            
         cboExpFr.Clear
         cboExpTo.Clear
         
         If Len(Trim(txtYearAccs166.text)) = 4 Then
            Call EXP_Fr.init("", txtYearAccs166.text, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, "")))
            Call EXP_To.init("", txtYearAccs166.text, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, "")))
            
            If Not EXP_Fr.LoadData_CboExpenseName(cboExpFr, False) Then
               cboExpFr.Clear
               GoTo BEFORE_EXIT
            End If
            If Not EXP_To.LoadData_CboExpenseName(cboExpTo, False) Then
               cboExpTo.Clear
               GoTo BEFORE_EXIT
            End If
         End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccs166_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccs166_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccs166)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccs166_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccs166_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   Call EXP_Fr.init("", txtYearAccs166.text, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, "")))
   Call EXP_To.init("", txtYearAccs166.text, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, "")))
   If Not EXP_Fr.LoadData_CboExpenseName(cboExpFr, False) Then
      cboExpFr.Clear
      GoTo BEFORE_EXIT
   End If
   If Not EXP_To.LoadData_CboExpenseName(cboExpTo, False) Then
      cboExpTo.Clear
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccs166_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetPrintCondition()
On Error GoTo ErrHandle
   Dim pCondition As String
   Dim separateChar As String
   Dim strTemp As String

   mCondition = ""
   separateChar = ""
         
   If Not Trim$(txtYearAccs166.text) = "" Then
      mCondition = mCondition & separateChar & Label11.Caption & " : " & txtYearAccs166.text
      separateChar = ", "
   End If
   
   If Not MskOrgAccs166.text = gConstOrgAddressFormat Then
      mCondition = mCondition & separateChar & Label1.Caption & " " & MskOrgAccs166.text & " : " & txtOrgAccs166.text
      If Not MskOrg2Accs166.text = gConstOrgAddressFormat Then
         mCondition = mCondition & separateChar & " " & Label2.Caption & " " & MskOrg2Accs166.text & " : " & txtOrg2Accs166.text
      End If
      separateChar = ", "
   End If
   
   If Not Mskdate(0).text = gConstMskDate Then
      mCondition = mCondition & separateChar & Label7.Caption & " : " & Mskdate(0).text
      If Not Mskdate(1).text = "" Then
         separateChar = " "
         mCondition = mCondition & separateChar & Label4.Caption & " : " & Mskdate(1).text
      End If
      separateChar = ", "
   End If
   
   If Not cboExpFr.text = "" Then
      mCondition = mCondition & separateChar & Label8.Caption & " : " & cboExpFr.text
      If Not cboExpTo.text = "" Then
         separateChar = " "
         mCondition = mCondition & separateChar & Label10.Caption & " : " & cboExpTo.text
      End If
      separateChar = ", "
   End If
   
   If Not Trim$(txtAmtFr.text) = "" Then
      mCondition = mCondition & separateChar & Label5.Caption & " : " & txtAmtFr.text
      If Not Trim$(txtAmtTo.text) = "" Then
         separateChar = " "
         mCondition = mCondition & separateChar & Label3.Caption & " : " & txtAmtTo.text
      End If
      separateChar = ", "
   End If
   
   strTemp = cboStage.text

   mCondition = mCondition & separateChar & Label6.Caption & " : " & strTemp
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub

