VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS164 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7380
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15120
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7380
   ScaleWidth      =   15120
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8460
      Top             =   6510
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   5
      Top             =   6570
      Width           =   1210
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10505
      TabIndex        =   4
      Top             =   6570
      Width           =   1210
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   0
      TabIndex        =   6
      Top             =   -60
      Width           =   11715
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1635
         Left            =   120
         TabIndex        =   8
         Top             =   150
         Width           =   11505
         Begin VB.CheckBox chkFlagAccs164 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผูกพันข้ามปี"
            Height          =   315
            Left            =   7590
            TabIndex        =   28
            Top             =   1203
            Width           =   1245
         End
         Begin VB.CommandButton cmdCalen 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   5360
            Picture         =   "frmACCS164.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   760
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrgName1 
            Caption         =   "..."
            Height          =   315
            Left            =   1980
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   390
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   2420
            Picture         =   "frmACCS164.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   760
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10140
            TabIndex        =   15
            Top             =   330
            Width           =   1210
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10140
            TabIndex        =   14
            Top             =   780
            Width           =   1210
         End
         Begin VB.Frame Frame6 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   480
            Left            =   1230
            TabIndex        =   10
            Top             =   1120
            Width           =   4095
            Begin VB.OptionButton Option1 
               BackColor       =   &H00FFFFFF&
               Caption         =   "รอหักเงิน ฯ"
               Height          =   315
               Left            =   60
               TabIndex        =   11
               Top             =   80
               Width           =   1275
            End
            Begin VB.OptionButton Option3 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งหมด"
               Height          =   315
               Left            =   3060
               TabIndex        =   13
               Top             =   80
               Value           =   -1  'True
               Width           =   855
            End
            Begin VB.OptionButton Option2 
               BackColor       =   &H00FFFFFF&
               Caption         =   "หักเงิน ฯ แล้ว"
               Height          =   315
               Left            =   1520
               TabIndex        =   12
               Top             =   80
               Width           =   1335
            End
         End
         Begin EMS.SmartTextBox txtF101NoAccs164 
            Height          =   315
            Left            =   7590
            TabIndex        =   9
            Top             =   390
            Width           =   2205
            _ExtentX        =   3889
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
         Begin EMS.SmartTextBox txtPvNo 
            Height          =   315
            Left            =   7590
            TabIndex        =   31
            Top             =   765
            Width           =   2205
            _ExtentX        =   3889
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
         Begin EMS.SmartTextBox txtOrgAccs164 
            Height          =   315
            Left            =   2400
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   390
            Width           =   3495
            _ExtentX        =   6165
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
         Begin MSMask.MaskEdBox MskOrgAccs164 
            Height          =   315
            Left            =   1230
            TabIndex        =   19
            Top             =   390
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
            Left            =   1230
            TabIndex        =   21
            Top             =   765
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
            Left            =   4170
            TabIndex        =   22
            Top             =   760
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นตอน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   615
            TabIndex        =   27
            Top             =   1263
            Width           =   525
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงวันที่ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3540
            TabIndex        =   26
            Top             =   820
            Width           =   540
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่กันเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   330
            TabIndex        =   25
            Top             =   825
            Width           =   810
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   450
            TabIndex        =   24
            Top             =   450
            Width           =   690
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-01"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6600
            TabIndex        =   23
            Top             =   450
            Width           =   855
         End
         Begin VB.Label lblPvNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบสำคัญจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6225
            TabIndex        =   7
            Top             =   825
            Width           =   1230
         End
      End
      Begin EMS.SmartTextBox txtSumAccs164 
         Height          =   315
         Left            =   8250
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   6180
         Width           =   2070
         _ExtentX        =   3651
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
      Begin GridEX20.GridEX grdEX 
         Height          =   4305
         Left            =   120
         TabIndex        =   32
         Top             =   1800
         Width           =   11475
         _ExtentX        =   20241
         _ExtentY        =   7594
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
         FormatStyle(1)  =   "frmACCS164.frx":0E00
         FormatStyle(2)  =   "frmACCS164.frx":0F5C
         FormatStyle(3)  =   "frmACCS164.frx":100C
         FormatStyle(4)  =   "frmACCS164.frx":10C0
         FormatStyle(5)  =   "frmACCS164.frx":1198
         FormatStyle(6)  =   "frmACCS164.frx":1250
         ImageCount      =   0
         PrinterProperties=   "frmACCS164.frx":1330
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินรวม "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7100
         TabIndex        =   30
         Top             =   6240
         Width           =   1095
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   1340
      TabIndex        =   0
      Top             =   6480
      Width           =   7100
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6570
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Width           =   1005
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   3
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
Attribute VB_Name = "frmACCS164"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS164"
Private Const SCREEN_ID = "ACCS164"
Private Const TITLE_NAME = "สืบค้นข้อมูลการกันเงินงบประมาณ"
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
   C_SEQ = 0
   C_ORG_DESCRIPTION
   C_RESERVE_DATE
   C_REF_TYPE_DESC
   C_F101_NO
   C_TOTAL_AMT
   C_STAGE
   C_ACC_CODE
   C_ACC_NAME
   C_PART_NAME
   C_REMARK
   C_RESERVE_ID
   C_ORG_CODE
   C_ORG_SUB_CODE
   C_ORG_NAME
   C_REF_TYPE
   C_COUNT
End Enum

Private Sub Init_Grid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdEX, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่กันเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ข้อมูลอ้างอิง", 8, jgexAlignLeft)

   m_TotalWidth = 30
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdEX, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   txtF101NoAccs164.text = ""
   txtPvNo.text = ""
   txtToFile.text = ""
   mskDate(0).text = gConstMskDate
   mskDate(1).text = gConstMskDate
   txtSumAccs164.text = ""

   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs164.text = gConstOrgFormat
      MskOrgAccs164.tag = ""
      txtOrgAccs164.text = ""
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
   Dim blnRequire As Boolean

   Validate = False

   If gUser.ORG_CENTER = FLAG_Y Then
      blnRequire = False
   Else
      blnRequire = True
   End If
   If Not Global_Validate_OrgCode(MskOrgAccs164, txtOrgAccs164, "หน่วยงาน", blnRequire) Then
      mLock.UnlockUI
      MskOrgAccs164.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), " วันที่กันเงิน ", " วันที่ถึง ", False, False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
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
Dim pData(COL.C_COUNT) As String
Dim i As Long
Dim cls As clsPipeData
Dim sDATE_FROM As String
Dim sDATE_TO As String
Dim sOption As String

Dim sOrgFrom As String
Dim sOrgTo As String
Dim bFirstDetail As Boolean
Dim sOldType As String
Dim sStage As String
Dim sTotal As Double
Dim sFlag As String

Dim strReserveId As String
Dim strOldReserveId As String
Dim strAccCode As String
Dim strAccName As String
Dim Cnt As Long

   LoadData = False

   mCArray.Clear

   Call SetPrintCondition

   sDATE_FROM = Trim$(mskDate(0).text)
   sDATE_TO = Trim$(mskDate(1).text)
   sOrgFrom = Trim$(MskOrgAccs164.tag)

   If Option1.value Then sOption = "R"
   If Option2.value Then sOption = "D"
   If Option3.value Then sOption = "A"

   If chkFlagAccs164.value Then
      sFlag = "Y"
   Else
      sFlag = "N"
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", MskOrgAccs164.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RESERVE_DATE_FR", DateDMY2YMD(sDATE_FROM)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RESERVE_DATE_TO", DateDMY2YMD(sDATE_TO)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_NO", txtF101NoAccs164.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_NO", txtPvNo.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STAGE", sOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMPOUND_FLAG", sFlag) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_SrhReserveMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_RESERVE_ID, "RESERVE_ID")
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_ORG_SUB_CODE, "ORG_SUBCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_RESERVE_DATE, "RESERVE_DATE")
   Call cls.SetValue(COL.C_REF_TYPE, "REF_TYPE")
   Call cls.SetValue(COL.C_F101_NO, "F101_NO")
   Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.C_STAGE, "STAGE")
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_PART_NAME, "PART_NAME")
   Call cls.SetValue(COL.C_REMARK, "REMARK")

   strReserveId = ""
   strOldReserveId = ""
   Cnt = 0
   For i = 0 To Rowcount - 1
         Cnt = Cnt + 1
         pData(COL.C_SEQ) = Cnt
         pData(COL.C_RESERVE_ID) = cls.GetValue(COL.C_RESERVE_ID)
         pData(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
         pData(COL.C_ORG_SUB_CODE) = cls.GetValue(COL.C_ORG_SUB_CODE)
         pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
         pData(COL.C_ORG_DESCRIPTION) = Format_Org(pData(COL.C_ORG_CODE) & pData(COL.C_ORG_SUB_CODE)) & " " & pData(COL.C_ORG_NAME)
         pData(COL.C_RESERVE_DATE) = ThaiDate(cls.GetValue(COL.C_RESERVE_DATE))
         pData(COL.C_REF_TYPE) = cls.GetValue(COL.C_REF_TYPE)
         pData(COL.C_REF_TYPE_DESC) = IIf(pData(COL.C_REF_TYPE) = gREF_DOC_TYPE_F128, gREF_DOC_TYPE_TEXT_F101, gREF_DOC_TYPE_TEXT_PV)
         pData(COL.C_F101_NO) = cls.GetValue(COL.C_F101_NO)

         sTotal = cls.GetValue(COL.C_TOTAL_AMT)
         tmSum = tmSum + sTotal
         pData(COL.C_TOTAL_AMT) = Format_Money(str(sTotal))

         sStage = cls.GetValue(COL.C_STAGE)
         If sStage = "D" Then pData(COL.C_STAGE) = "หักเงินฯ แล้ว"
         If sStage = "R" Then pData(COL.C_STAGE) = "กันเงินฯ "
         If sStage = "A" Then pData(COL.C_STAGE) = "ทั้งหมด"

         pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
         pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
         pData(COL.C_PART_NAME) = cls.GetValue(COL.C_PART_NAME)
         pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)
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

Private Sub chkFlagAccs164_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ConditionChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkFlagAccs164_Click")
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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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
   Call ClearGrid
   If MskOrgAccs164.Enabled = True Then MskOrgAccs164.SetFocus Else: mskDate(0).SetFocus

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdOrgClick(MskOrgAccs164, txtOrgAccs164)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrgName1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
   cls.ColumnFormat = "2|8|4|3|5|4|3|3|9|8|5"
   cls.ColumnAdjust = "0|0.9|0|0|0.9|0.9|0|0|0.9|0|0|"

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
      If MskOrgAccs164.Visible And MskOrgAccs164.Enabled Then MskOrgAccs164.SetFocus
   Else
      txtSumAccs164.text = Format_Money(str(tmSum))
      iMode = Ready
      mLock.UnlockUI
      If grdEX.Visible And grdEX.Enabled Then grdEX.SetFocus
   End If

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

   MskOrgAccs164.text = Format_Org(gUser.ORG_FULLCODE)
   MskOrgAccs164.tag = gUser.ORG_ID
   txtOrgAccs164.text = gUser.Org_Name

   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs164.Enabled = True
      cmdFindOrgName1.Enabled = True
   Else
      MskOrgAccs164.Enabled = False
      cmdFindOrgName1.Enabled = False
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

   Call ConditionChange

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

   Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Mskdate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs164_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtOrgAccs164.text = ""
   MskOrgAccs164.tag = ""
   Call ConditionChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs164_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs164_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrgAccs164)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs164_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs164_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim cls As clsOrg

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, MskOrgAccs164) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgAccs164.text = cls.Org_Name

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs164_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer

   If gUser.ORG_CENTER = FLAG_Y Then
      lblOrg.ForeColor = &H0&
   Else
      lblOrg.ForeColor = &HFF0000
   End If

   Index = 0

   MskOrgAccs164.tabIndex = Index
   Index = Index + 1
   txtOrgAccs164.tabIndex = Index
   Index = Index + 1
   mskDate(0).tabIndex = Index
   Index = Index + 1
   cmdCalen(0).tabIndex = Index
   Index = Index + 1
   mskDate(1).tabIndex = Index
   Index = Index + 1
   cmdCalen(1).tabIndex = Index
   Index = Index + 1
   Option1.tabIndex = Index
   Index = Index + 1
   Option2.tabIndex = Index
   Index = Index + 1
   Option3.tabIndex = Index
   Index = Index + 1
   txtF101NoAccs164.tabIndex = Index
   Index = Index + 1
   txtPvNo.tabIndex = Index
   Index = Index + 1
   chkFlagAccs164.tabIndex = Index
   Index = Index + 1

   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdEX.tabIndex = Index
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   Call ConditionChange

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

   Call ConditionChange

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

   Call ConditionChange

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

Private Sub txtF101NoAccs164_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ConditionChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101NoAccs164_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101NoAccs164_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtF101NoAccs164)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF101NoAccs164_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPvNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ConditionChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPvNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPvNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPvNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPvNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ConditionChange()
On Error GoTo ErrHandle

   txtSumAccs164.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

   Call setModePrint(Initial)

   mCondition = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearWhenCondChange")
   Err.Raise gErrhandler.LastErrNo, "ClearWhenCondChange", gErrhandler.LastErrMsg
End Sub

Private Sub SetPrintCondition()
On Error GoTo ErrHandle
   Dim pCondition As String
   Dim separateChar As String
   Dim strTemp As String

   mCondition = ""
   separateChar = ""

   If Not MskOrgAccs164.text = gConstOrgAddressFormat Then
      mCondition = mCondition & separateChar & lblOrg.Caption & " " & MskOrgAccs164.text & " : " & txtOrgAccs164.text
      separateChar = ", "
   End If

   If Not mskDate(0).text = gConstMskDate Then
      mCondition = mCondition & separateChar & Label7.Caption & " : " & mskDate(0).text
      If Not mskDate(1).text = "" Then
         separateChar = " "
         mCondition = mCondition & separateChar & Label4.Caption & " : " & mskDate(1).text
      End If
      separateChar = ", "
   End If

   If Not Trim$(txtF101NoAccs164.text) = "" Then
      mCondition = mCondition & separateChar & Label8.Caption & " : " & txtF101NoAccs164.text
      separateChar = ", "
   End If

   If Not Trim$(txtPvNo.text) = "" Then
      mCondition = mCondition & separateChar & lblPvNo.Caption & " : " & txtPvNo.text
      separateChar = ", "
   End If

   strTemp = ""
   If Option1.value Then
      strTemp = Option1.Caption
   ElseIf Option2.value Then
      strTemp = Option2.Caption
   ElseIf Option3.value Then
      strTemp = Option3.Caption
   End If
   mCondition = mCondition & separateChar & Label6.Caption & " : " & strTemp
   separateChar = ", "

   strTemp = ""
   If chkFlagAccs164.value Then
      strTemp = "ใช่"
   Else
      strTemp = "ไม่ใช่"
   End If
   mCondition = mCondition & separateChar & chkFlagAccs164.Caption & " : " & strTemp

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub

