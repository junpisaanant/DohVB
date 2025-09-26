VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS161 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7890
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7890
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10505
      TabIndex        =   25
      Top             =   6615
      Width           =   1210
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   30
      TabIndex        =   20
      Top             =   6615
      Width           =   1210
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   26
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2200
         Left            =   90
         TabIndex        =   28
         Top             =   150
         Width           =   11535
         Begin EMS.SmartTextBox txtYearAccs129 
            Height          =   315
            Left            =   2160
            TabIndex        =   0
            Top             =   270
            Width           =   765
            _ExtentX        =   1349
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin MSMask.MaskEdBox MskOrg2Accs129 
            Height          =   315
            Left            =   2160
            TabIndex        =   9
            Top             =   1350
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdFindOrgName2 
            Caption         =   "..."
            Height          =   315
            Left            =   2910
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1350
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrg2Accs129 
            Height          =   315
            Left            =   3330
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   1350
            Width           =   4605
            _ExtentX        =   8123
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
         Begin VB.Frame Frame6 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   375
            Left            =   2070
            TabIndex        =   29
            Top             =   1700
            Width           =   5175
            Begin VB.OptionButton Option1 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ร่าง"
               Height          =   315
               Left            =   120
               TabIndex        =   12
               Top             =   50
               Width           =   800
            End
            Begin VB.OptionButton Option2 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ส่งให้ศูนย์ฯ"
               Height          =   315
               Left            =   960
               TabIndex        =   13
               Top             =   50
               Width           =   1335
            End
            Begin VB.OptionButton Option3 
               BackColor       =   &H00FFFFFF&
               Caption         =   "รับเงินโอน"
               Height          =   315
               Left            =   2400
               TabIndex        =   14
               Top             =   50
               Width           =   1215
            End
            Begin VB.OptionButton Option4 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งหมด"
               Height          =   315
               Left            =   3840
               TabIndex        =   15
               Top             =   50
               Value           =   -1  'True
               Width           =   855
            End
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10020
            TabIndex        =   17
            Top             =   660
            Width           =   1210
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10020
            TabIndex        =   16
            Top             =   270
            Width           =   1210
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   3315
            Picture         =   "frmACCS161.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrgName1 
            Caption         =   "..."
            Height          =   315
            Left            =   2910
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgAccs129 
            Height          =   315
            Left            =   3330
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   990
            Width           =   4605
            _ExtentX        =   8123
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
         Begin MSMask.MaskEdBox MskOrgAccs129 
            Height          =   315
            Left            =   2160
            TabIndex        =   6
            Top             =   990
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdCalen 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   5655
            Picture         =   "frmACCS161.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   0
            Left            =   2160
            TabIndex        =   2
            Top             =   630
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
            Left            =   4500
            TabIndex        =   4
            Top             =   630
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtNoAccs129 
            Height          =   315
            Left            =   4500
            TabIndex        =   1
            Top             =   270
            Width           =   765
            _ExtentX        =   1349
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
            MaxLength       =   2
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
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ครั้งที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4020
            TabIndex        =   36
            Top             =   330
            Width           =   375
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   790
            TabIndex        =   35
            Top             =   1050
            Width           =   1260
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1870
            TabIndex        =   34
            Top             =   1410
            Width           =   180
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่บันทึกโอนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   745
            TabIndex        =   33
            Top             =   690
            Width           =   1305
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงวันที่ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3900
            TabIndex        =   32
            Top             =   690
            Width           =   540
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1180
            TabIndex        =   31
            Top             =   330
            Width           =   870
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นตอน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1525
            TabIndex        =   30
            Top             =   1790
            Width           =   525
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   4410
         Left            =   60
         TabIndex        =   27
         Top             =   2220
         Width           =   11610
         Begin GridEX20.GridEX grdEX 
            Height          =   3775
            Left            =   30
            TabIndex        =   18
            Top             =   200
            Width           =   11505
            _ExtentX        =   20294
            _ExtentY        =   6668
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
            FormatStyle(1)  =   "frmACCS161.frx":0E00
            FormatStyle(2)  =   "frmACCS161.frx":0F5C
            FormatStyle(3)  =   "frmACCS161.frx":100C
            FormatStyle(4)  =   "frmACCS161.frx":10C0
            FormatStyle(5)  =   "frmACCS161.frx":1198
            FormatStyle(6)  =   "frmACCS161.frx":1250
            ImageCount      =   0
            PrinterProperties=   "frmACCS161.frx":1330
         End
         Begin EMS.SmartTextBox txtSumAccs129 
            Height          =   315
            Left            =   9705
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   4050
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
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินรวม "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8460
            TabIndex        =   37
            Top             =   4095
            Width           =   1200
         End
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8490
      Top             =   6660
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   1400
      TabIndex        =   21
      Top             =   6510
      Width           =   7100
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   120
         TabIndex        =   22
         Top             =   180
         Width           =   1005
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6570
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   23
         Top             =   150
         Width           =   5370
         _ExtentX        =   9472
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
Attribute VB_Name = "frmACCS161"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS161"
Private Const SCREEN_ID = "ACCS161"
Private Const TITLE_NAME = "สืบค้นข้อมูลเงินโอนขายบิล"
Private CountAct As Long
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode As Long

Private SCREEN_NO As String
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCondition As String

Dim blnEOF As Boolean

Dim tmSum As Double
Private iMode As Enum_ScrMode

Private Enum COL
      SEQ = 0
      ORG_DESCRIPTION
      BUDGET_YEAR
      SEND_NO
      send_doc_date
      TOTAL_AMT
      RECEIVE_DATE
      RECEIVE_DOC_NO
      stage
      ORG_FULLCODE
      Org_Name
      ORG_ID
      RECEIVE_FLAG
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกโอนเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับเงินโอนตามระบบ GFMIS", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิงตามระบบ GFMIS", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอน", 2, jgexAlignCenter)

   m_TotalWidth = 18
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdEX, mCArray, , False)

'   mCGridEX.ColumnFormat(CONST_1 + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_2 + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_3 + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_4 + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_5 + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_6 + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_7 + 1) = cfNone
'   mCGridEX.ColumnFormat(6 + 1) = cfNone
'   mCGridEX.ColumnFormat(7 + 1) = cfNone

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

   txtYearAccs129.text = ""
   txtNoAccs129.text = ""
   txtToFile.text = ""
   txtSumAccs129.text = ""
   
   Mskdate(0).text = gConstMskDate
   Mskdate(1).text = gConstMskDate
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs129.text = gConstOrgFormat
      MskOrgAccs129.tag = ""
      txtOrgAccs129.text = ""
      MskOrg2Accs129.text = gConstOrgFormat
      MskOrg2Accs129.tag = ""
      txtOrg2Accs129.text = ""
      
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
   
   txtSumAccs129.text = ""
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
Dim cls As clsOrg
      
   If Len(Trim$(txtYearAccs129.text)) <> 0 Then
      If Len(Trim$(txtYearAccs129.text)) <> 4 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ 4 หลัก ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtYearAccs129.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Mskdate(1).text = gConstMskDate Then Mskdate(1).text = Mskdate(0).text
   
   If Not AccValidate_Date_FromTo(Mskdate(0).text, Mskdate(1).text, " วันที่บันทึก ", " วันที่ถึง ") Then
      mLock.UnlockUI
      Mskdate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   

   If Not Global_Validate_OrgCode_FromTo(MskOrgAccs129, MskOrg2Accs129, txtOrgAccs129, txtOrg2Accs129, False, True, "ศูนย์เครื่องจักรกล จาก", "ศูนย์เครื่องจักรกล ถึง") Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
    
   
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
   
   Dim sOrgFrom As String
   Dim sOrgTo As String
   Dim bFirstDetail As Boolean
   Dim sOldType As String
   Dim sStage As String
   Dim sTotal As Double
   
   LoadData = False

   mCArray.Clear
   
   Call SetPrintCondition
   
   sBUDGET_YEAR = Trim$(txtYearAccs129.text)
   sDATE_FROM = Trim$(Mskdate(0).text)
   sDATE_TO = Trim$(Mskdate(1).text)
   sOrgFrom = Trim$(MskOrgAccs129.tag)
   sOrgTo = Trim$(MskOrg2Accs129.tag)
   
      If Option1.value Then sOption = "D"
      If Option2.value Then sOption = "S"
      If Option3.value Then sOption = "R"
      If Option4.value Then sOption = "A"
          
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Unformat_Org(MskOrgAccs129.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(MskOrg2Accs129.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_DOC_DATE_FR", DateDMY2YMD(sDATE_FROM)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_DOC_DATE_TO", DateDMY2YMD(sDATE_TO)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_NO", txtNoAccs129.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STAGE", sOption) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_SrhBranchBudget", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.ORG_ID, "Org_ID")
   Call cls.SetValue(COL.ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.Org_Name, "ORG_NAME")
   Call cls.SetValue(COL.BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.send_doc_date, "SEND_DOC_DATE ")
   Call cls.SetValue(COL.TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.RECEIVE_DATE, "RECEIVE_DATE")
   Call cls.SetValue(COL.RECEIVE_DOC_NO, "RECEIVE_DOC_NO")
   Call cls.SetValue(COL.SEND_NO, "SEND_NO")
   Call cls.SetValue(COL.stage, "STAGE")
   Call cls.SetValue(COL.RECEIVE_FLAG, "RECEIVE_FLAG")
   For i = 0 To Rowcount - 1
      pData(COL.SEQ) = i + 1
      
      pData(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pData(COL.ORG_FULLCODE) = cls.GetValue(COL.ORG_FULLCODE)
      pData(COL.Org_Name) = cls.GetValue(COL.Org_Name)
      pData(COL.BUDGET_YEAR) = cls.GetValue(COL.BUDGET_YEAR)
      pData(COL.SEND_NO) = cls.GetValue(COL.SEND_NO)
      pData(COL.send_doc_date) = ThaiDate(cls.GetValue(COL.send_doc_date))
      pData(COL.RECEIVE_DATE) = ThaiDate(cls.GetValue(COL.RECEIVE_DATE))
      pData(COL.RECEIVE_DOC_NO) = cls.GetValue(COL.RECEIVE_DOC_NO)
      pData(COL.ORG_DESCRIPTION) = Format_Org(pData(COL.ORG_FULLCODE)) & " " & pData(COL.Org_Name)
     pData(COL.RECEIVE_FLAG) = cls.GetValue(COL.RECEIVE_FLAG)
     sTotal = cls.GetValue(COL.TOTAL_AMT)
     tmSum = tmSum + sTotal
     pData(COL.TOTAL_AMT) = Format_Money(str(sTotal))
     
     
     sStage = cls.GetValue(COL.stage)
     
     
         If sStage = "D" Then pData(COL.stage) = "ร่าง"
         If sStage = "S" And pData(COL.RECEIVE_FLAG) = "N" Then pData(COL.stage) = "ส่งให้ศูนย์ฯ"
         If sStage = "S" And pData(COL.RECEIVE_FLAG) = "Y" Then pData(COL.stage) = "รับเงินโอน"
         If sStage = "A" Then pData(COL.stage) = "ทั้งหมด"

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
Call OnCmdOrgClick(MskOrg2Accs129, txtOrg2Accs129)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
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
   txtYearAccs129.SetFocus
   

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
Call OnCmdOrgClick(MskOrgAccs129, txtOrgAccs129)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFindOrgName2_Click()
On Error GoTo ErrHandle
Call OnCmdOrgClick(MskOrg2Accs129, txtOrg2Accs129)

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
   cls.ColumnFormat = "1|7|2|1|3|3|4|4|2"
   cls.ColumnAdjust = "0|0.9|0|0|0|0.9|0|0|0"
   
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
      If txtYearAccs129.Visible And txtYearAccs129.Enabled Then txtYearAccs129.SetFocus
   Else
      iMode = Ready
      mLock.UnlockUI
      If grdEX.Visible And grdEX.Enabled Then grdEX.SetFocus
   End If
   
   txtSumAccs129.text = Format_Money(str(tmSum))
   
   Call setModePrint(iMode)
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   SCREEN_NO = "ACCS161"
   Me.tag = SCREEN_NO
   
   Call InitForm_Style(Me, True, True)
   Call Init_Grid
   Call SetTabIndex
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   
   iMode = Initial
   Call setModePrint(iMode)
'   txtYearAccs129.SetFocus
   
   MskOrgAccs129.text = Format_Org(gUser.ORG_FULLCODE)
   MskOrgAccs129.tag = gUser.ORG_ID
   txtOrgAccs129.text = gUser.Org_Name

   MskOrg2Accs129.text = Format_Org(gUser.ORG_FULLCODE)
   MskOrg2Accs129.tag = gUser.ORG_ID
   txtOrg2Accs129.text = gUser.Org_Name
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs129.Enabled = True
      cmdFindOrgName1.Enabled = True
   Else
      MskOrgAccs129.Enabled = False
      cmdFindOrgName1.Enabled = False
   End If
   
    If gUser.ORG_CENTER = "Y" Then
      MskOrg2Accs129.Enabled = True
      cmdFindOrgName2.Enabled = True
   Else
      MskOrg2Accs129.Enabled = False
      cmdFindOrgName2.Enabled = False
   End If
   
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
txtSumAccs129.text = ""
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

Private Sub MskOrg2Accs129_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   txtSumAccs129.text = ""
   txtOrg2Accs129.text = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg2Accs129_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg2Accs129_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrg2Accs129)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg2Accs129_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs129_Change()

On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   txtSumAccs129.text = ""
   txtOrgAccs129.text = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs129_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs129_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrgAccs129)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs129_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs129_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(cls, MskOrgAccs129) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgAccs129.text = cls.Org_Name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs129_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg2Accs129_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, MskOrg2Accs129) Then
         GoTo BEFORE_EXIT
   End If
   txtOrg2Accs129.text = cls.Org_Name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg2Accs129_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYearAccs129.TabIndex = Index
   Index = Index + 1
   txtNoAccs129.TabIndex = Index
   Index = Index + 1
   Mskdate(0).TabIndex = Index
   Index = Index + 1
   Mskdate(1).TabIndex = Index
   Index = Index + 1
   MskOrgAccs129.TabIndex = Index
   Index = Index + 1
   cmdFindOrgName1.TabIndex = Index
   Index = Index + 1
   MskOrg2Accs129.TabIndex = Index
   Index = Index + 1
   cmdFindOrgName2.TabIndex = Index
   Index = Index + 1
   Option1.TabIndex = Index
   Index = Index + 1
   Option2.TabIndex = Index
   Index = Index + 1
   Option3.TabIndex = Index
   Index = Index + 1
   Option4.TabIndex = Index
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


Private Sub Option1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

txtSumAccs129.text = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "Option1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Option2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

txtSumAccs129.text = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "Option2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Option3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

txtSumAccs129.text = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "Option3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Option4_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

txtSumAccs129.text = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "Option4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNoAccs129_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
txtSumAccs129.text = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "txtNoAccs129_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNoAccs129_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtNoAccs129)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNoAccs129_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccs129_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
txtSumAccs129.text = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccs129_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccs129_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtYearAccs129)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccs129_GotFocus")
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
         
   If Not Trim$(txtYearAccs129.text) = "" Then
      mCondition = mCondition & separateChar & Label5.Caption & " : " & txtYearAccs129.text
      separateChar = ", "
   End If
   
   If Not Trim$(txtNoAccs129.text) = "" Then
      mCondition = mCondition & separateChar & Label8.Caption & " : " & txtNoAccs129.text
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
   
   If Not MskOrgAccs129.text = gConstOrgAddressFormat Then
      mCondition = mCondition & separateChar & Label1.Caption & " " & MskOrgAccs129.text & " : " & txtOrgAccs129.text
      If Not MskOrg2Accs129.text = gConstOrgAddressFormat Then
         mCondition = mCondition & separateChar & " " & Label2.Caption & " " & MskOrg2Accs129.text & " : " & txtOrg2Accs129.text
      End If
      separateChar = ", "
   End If
   
   strTemp = ""
   If Option1.value Then
      strTemp = Option1.Caption
   ElseIf Option2.value Then
      strTemp = Option2.Caption
   ElseIf Option3.value Then
      strTemp = Option3.Caption
   ElseIf Option4.value Then
      strTemp = Option4.Caption
   End If
   mCondition = mCondition & separateChar & Label6.Caption & " : " & strTemp
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub
