VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS165 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7380
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15120
   FillColor       =   &H00FFFFFF&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7380
   ScaleWidth      =   15120
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   18
      Top             =   6540
      Width           =   1210
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   -30
      TabIndex        =   17
      Top             =   6570
      Width           =   1210
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8370
      Top             =   6510
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1335
         Left            =   90
         TabIndex        =   1
         Top             =   120
         Width           =   11535
         Begin EMS.SmartTextBox txtPvNoAccs165 
            Height          =   315
            Left            =   7470
            TabIndex        =   23
            Top             =   780
            Width           =   2295
            _ExtentX        =   4048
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
         Begin EMS.SmartTextBox txtF128NoAccs165 
            Height          =   315
            Left            =   7470
            TabIndex        =   7
            Top             =   390
            Width           =   2295
            _ExtentX        =   4048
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
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10140
            TabIndex        =   6
            Top             =   780
            Width           =   1210
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10140
            TabIndex        =   5
            Top             =   330
            Width           =   1210
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   2295
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   780
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrgName1 
            Caption         =   "..."
            Height          =   315
            Left            =   1875
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   390
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   4800
            Style           =   1  'Graphical
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   780
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgAccs165 
            Height          =   315
            Left            =   2295
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   390
            Width           =   3645
            _ExtentX        =   6429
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
         Begin MSMask.MaskEdBox MskOrgAccs165 
            Height          =   315
            Left            =   1110
            TabIndex        =   9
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
            Left            =   1110
            TabIndex        =   10
            Top             =   780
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
            Left            =   3615
            TabIndex        =   11
            Top             =   780
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบสำคัญจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6105
            TabIndex        =   24
            Top             =   840
            Width           =   1230
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ พ.1-28"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6465
            TabIndex        =   15
            Top             =   450
            Width           =   870
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   330
            TabIndex        =   14
            Top             =   450
            Width           =   690
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่หักเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   225
            TabIndex        =   13
            Top             =   840
            Width           =   795
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงวันที่ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2940
            TabIndex        =   12
            Top             =   840
            Width           =   540
         End
      End
      Begin EMS.SmartTextBox txtSumAccs165 
         Height          =   315
         Left            =   9000
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   6150
         Width           =   2610
         _ExtentX        =   4604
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
         Height          =   4515
         Left            =   90
         TabIndex        =   26
         Top             =   1560
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   7964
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
         FormatStyle(1)  =   "frmACCS165.frx":0000
         FormatStyle(2)  =   "frmACCS165.frx":015C
         FormatStyle(3)  =   "frmACCS165.frx":020C
         FormatStyle(4)  =   "frmACCS165.frx":02C0
         FormatStyle(5)  =   "frmACCS165.frx":0398
         FormatStyle(6)  =   "frmACCS165.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmACCS165.frx":0530
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินรวม "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7740
         TabIndex        =   16
         Top             =   6210
         Width           =   1095
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   1240
      TabIndex        =   19
      Top             =   6450
      Width           =   7100
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   230
         Width           =   1005
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6570
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   200
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   22
         Top             =   195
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
Attribute VB_Name = "frmACCS165"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS165"
Private Const SCREEN_ID = "ACCS165"
Private Const TITLE_NAME = "สืบค้นข้อมูลการหักเงินงบประมาณ"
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
   DEBIT_DATE
   REF_TYPE_DESC
   REF_DOC_NO
   TOTAL_AMT
   DEBIT_ID
   Org_Code
   Org_SubCode
   Org_Name
   ref_type
   count
End Enum

Private Sub Init_Grid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdEX, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 12, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่หักเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสาร", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 5, jgexAlignRight)

   m_TotalWidth = 35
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

   txtF128NoAccs165.text = ""
   txtPvNoAccs165.text = ""
   txtToFile.text = ""
   Mskdate(0).text = gConstMskDate
   Mskdate(1).text = gConstMskDate
   txtSumAccs165.text = ""
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs165.text = gConstOrgFormat
      MskOrgAccs165.tag = ""
      txtOrgAccs165.text = ""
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
   If Not Global_Validate_OrgCode(MskOrgAccs165, txtOrgAccs165, "หน่วยงาน", blnRequire) Then
      mLock.UnlockUI
      MskOrgAccs165.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(Mskdate(0), Mskdate(1), " วันที่หักเงิน ", " วันที่ถึง ", False, False) Then
      mLock.UnlockUI
      Mskdate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If mskDate(1).text = gConstMskDate Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      mskDate(1).SetFocus
'      GoTo BEFORE_EXIT
'   End If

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
   
   sDATE_FROM = Trim$(Mskdate(0).text)
   sDATE_TO = Trim$(Mskdate(1).text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", MskOrgAccs165.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEBIT_DATE_FR", DateDMY2YMD(sDATE_FROM)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEBIT_DATE_TO", DateDMY2YMD(sDATE_TO)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F128_NO", txtF128NoAccs165.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_NO", txtPvNoAccs165.text) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_SrhDebitMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.DEBIT_ID, "DEBIT_ID")
   Call cls.SetValue(COL.Org_Code, "ORG_CODE")
   Call cls.SetValue(COL.Org_SubCode, "ORG_SUBCODE")
   Call cls.SetValue(COL.Org_Name, "ORG_NAME")
   Call cls.SetValue(COL.DEBIT_DATE, "DEBIT_DATE")
   Call cls.SetValue(COL.ref_type, "REF_TYPE ")
   Call cls.SetValue(COL.REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.TOTAL_AMT, "TOTAL_AMT")

   For i = 0 To Rowcount - 1
      pData(COL.SEQ) = i + 1

      pData(COL.DEBIT_ID) = cls.GetValue(COL.DEBIT_ID)
      pData(COL.Org_Code) = cls.GetValue(COL.Org_Code)
      pData(COL.Org_SubCode) = cls.GetValue(COL.Org_SubCode)
      pData(COL.Org_Name) = cls.GetValue(COL.Org_Name)
      pData(COL.ORG_DESCRIPTION) = Format_Org(pData(COL.Org_Code) & pData(COL.Org_SubCode)) & " " & pData(COL.Org_Name)
      pData(COL.REF_DOC_NO) = cls.GetValue(COL.REF_DOC_NO)
      pData(COL.DEBIT_DATE) = ThaiDate(cls.GetValue(COL.DEBIT_DATE))
      sStage = cls.GetValue(COL.ref_type)
      pData(COL.ref_type) = sStage
      If sStage = "1" Then pData(COL.REF_TYPE_DESC) = gREF_DOC_TYPE_TEXT_PV '"ใบสำคัญจ่าย"
      If sStage = "2" Then pData(COL.REF_TYPE_DESC) = gREF_DOC_TYPE_TEXT_F128 & "/สัญญา" '"ใบสั่งซื้อ / ใบสั่งจ้าง"

      sTotal = cls.GetValue(COL.TOTAL_AMT)
      tmSum = tmSum + sTotal
      pData(COL.TOTAL_AMT) = Format_Money(str(sTotal))
      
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
   If MskOrgAccs165.Enabled = True Then MskOrgAccs165.SetFocus Else: Mskdate(0).SetFocus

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

   Call OnCmdOrgClick(MskOrgAccs165, txtOrgAccs165)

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsPrintGrid
   Load frmPreview
   
   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   cls.set_CONDITION = mCondition
   cls.ColumnFormat = "2|11|4|5|8|5"
   cls.ColumnAdjust = "0|0.9|0|0|0.9|0"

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

   tmSum = 0
   
   If Not Validate Then GoTo BEFORE_EXIT
   
   If Not LoadData Then
      iMode = Initial
      mLock.UnlockUI
      If MskOrgAccs165.Visible And MskOrgAccs165.Enabled Then MskOrgAccs165.SetFocus
   Else
      txtSumAccs165.text = Format_Money(str(tmSum))
      iMode = Ready
      mLock.UnlockUI
      If grdEX.Visible And grdEX.Enabled Then grdEX.SetFocus
   End If
   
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
   
   SCREEN_NO = "ACCM102"
   Me.tag = SCREEN_NO
   
   Call InitForm_Style(Me, True, True)
   Call Init_Grid
   Call SetTabIndex
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   
   iMode = Initial
   Call setModePrint(iMode)
   
   MskOrgAccs165.text = Format_Org(gUser.ORG_FULLCODE)
   MskOrgAccs165.tag = gUser.ORG_ID
   txtOrgAccs165.text = gUser.Org_Name

   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs165.Enabled = True
      cmdFindOrgName1.Enabled = True
   Else
      MskOrgAccs165.Enabled = False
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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtSumAccs165.text = ""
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

Private Sub MskOrgAccs165_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtSumAccs165.text = ""
   txtOrgAccs165.text = ""
   MskOrgAccs165.tag = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs165_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs165_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrgAccs165)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs165_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs165_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim cls As clsOrg

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
      If Not GetOrg_Acc(cls, MskOrgAccs165) Then
         GoTo BEFORE_EXIT
   End If
   
   txtOrgAccs165.text = cls.Org_Name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs165_KeyPress")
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
   
   MskOrgAccs165.TabIndex = Index
   Index = Index + 1
   txtOrgAccs165.TabIndex = Index
   Index = Index + 1
   Mskdate(0).TabIndex = Index
   Index = Index + 1
   cmdCalen(0).TabIndex = Index
   Index = Index + 1
   Mskdate(1).TabIndex = Index
   Index = Index + 1
   cmdCalen(1).TabIndex = Index
   Index = Index + 1
   txtF128NoAccs165.TabIndex = Index
   Index = Index + 1
   txtPvNoAccs165.TabIndex = Index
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

Private Sub txtF128NoAccs165_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtSumAccs165.text = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "txtF128NoAccs165_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF128NoAccs165_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtF128NoAccs165)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF128NoAccs165_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPvNoAccs165_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtSumAccs165.text = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "txtPvNoAccs165_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPvNoAccs165_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtPvNoAccs165)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPvNoAccs165_GotFocus")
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
         
   If Not MskOrgAccs165.text = gConstOrgAddressFormat Then
      mCondition = mCondition & separateChar & lblOrg.Caption & " " & MskOrgAccs165.text & " : " & txtOrgAccs165.text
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
   
   If Not Trim$(txtF128NoAccs165.text) = "" Then
      mCondition = mCondition & separateChar & Label8.Caption & " : " & txtF128NoAccs165.text
      separateChar = ", "
   End If
   
   If Not Trim$(txtPvNoAccs165.text) = "" Then
      mCondition = mCondition & separateChar & Label2.Caption & " : " & txtPvNoAccs165.text
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub

