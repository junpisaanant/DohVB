VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS231s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลการบันทึกจับคู่ (Mapping) ใบเสร็จรับเงินเข้ากับใบแจ้งหนี้ [ACCS231s]"
   ClientHeight    =   5940
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9435
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5940
   ScaleWidth      =   9435
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5925
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9480
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   7980
         TabIndex        =   8
         Top             =   5430
         Width           =   1335
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   105
         TabIndex        =   7
         Top             =   5430
         Width           =   1335
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1815
         Left            =   120
         TabIndex        =   1
         Top             =   90
         Width           =   9195
         Begin VB.ComboBox cboType 
            Height          =   315
            Left            =   5070
            Style           =   2  'Dropdown List
            TabIndex        =   22
            Top             =   990
            Width           =   2535
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   2400
            TabIndex        =   21
            Top             =   990
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.CommandButton cmdDate 
            Height          =   320
            Index           =   1
            Left            =   6180
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   1350
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   320
            Index           =   0
            Left            =   3510
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   1350
            Width           =   375
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   2400
            TabIndex        =   12
            Top             =   270
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   2400
            TabIndex        =   10
            Top             =   630
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7710
            TabIndex        =   4
            Top             =   720
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7710
            TabIndex        =   3
            Top             =   240
            Width           =   1335
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   3135
            TabIndex        =   2
            Top             =   630
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3540
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   630
            Width           =   4035
            _ExtentX        =   7117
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   2400
            TabIndex        =   17
            Top             =   1350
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
            Left            =   5070
            TabIndex        =   18
            Top             =   1350
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   4830
            TabIndex        =   16
            Top             =   1410
            Width           =   180
         End
         Begin VB.Label lblDateFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่บันทึก"
            Height          =   195
            Left            =   1590
            TabIndex        =   15
            Top             =   1410
            Width           =   750
         End
         Begin VB.Label lblType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภท"
            Height          =   195
            Left            =   4455
            TabIndex        =   14
            Top             =   1050
            Width           =   555
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบแจ้งหนี้/เพิ่มหนี้"
            Height          =   195
            Left            =   675
            TabIndex        =   13
            Top             =   1050
            Width           =   1665
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   600
            TabIndex        =   11
            Top             =   330
            Width           =   1740
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใบแจ้งหนี้/เพิ่มหนี้ของหน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   90
            TabIndex        =   6
            Top             =   690
            Width           =   2250
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3465
         Left            =   120
         TabIndex        =   9
         Top             =   1950
         Width           =   9195
         _ExtentX        =   16219
         _ExtentY        =   6112
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS231s.frx":0000
         FormatStyle(2)  =   "frmACCS231s.frx":015C
         FormatStyle(3)  =   "frmACCS231s.frx":020C
         FormatStyle(4)  =   "frmACCS231s.frx":02C0
         FormatStyle(5)  =   "frmACCS231s.frx":0398
         FormatStyle(6)  =   "frmACCS231s.frx":0450
         FormatStyle(7)  =   "frmACCS231s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS231s.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS231s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS231s"
Private Const SCREEN_ID = "ACCS231s"
Private Const TITLE_NAME = "ค้นหาข้อมูลการบันทึกจับคู่ (Mapping) ใบแจ้งหนี้ค่าเช่าเข้ากับใบเสร็จรับเงิน/ใบลดหนี้"

Private Const MAPPING_RCP As String = "Mapping กับใบเสร็จรับเงิน"
Private Const MAPPING_CN As String = "Mapping กับใบลดหนี้ค่าเช่า"
Private Const MAPPING_RCP_TYPE As String = "I"
Private Const MAPPING_CN_TYPE As String = "R"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI

Private m_CANCEL As Boolean
Private m_MAPPING_ID As String
Private m_ORG_ID As String
Private m_BUDGET_YEAR As String

Private Enum COL
   C_MAPPING_DATE
   C_DOC_NO
   C_SK_DOC_NO
   C_SK_DOC_DATE
   C_INV_AMT
   C_MAP_AMT
   C_MAPPING_TYPE
   C_RECORDER_NAME
   C_MAPPING_ID
   C_COUNT
End Enum

Public Property Get P_SELECT_CANCEL() As Boolean
   P_SELECT_CANCEL = m_CANCEL
End Property

Public Property Get P_MAPPING_ID() As String
   P_MAPPING_ID = m_MAPPING_ID
End Property

Public Property Get P_ORG_ID() As String
   P_ORG_ID = m_ORG_ID
End Property

Public Property Get P_BUDGET_YEAR() As String
   P_BUDGET_YEAR = m_BUDGET_YEAR
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle

   txtYear.Text = gUser.Default_Budget_Year
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   txtDocNo.Text = ""
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   cboType.listindex = 2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearCondition")
   err.Raise gErrhandler.LastErrNo, "clearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearGrid")
   err.Raise gErrhandler.LastErrNo, "clearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYear.TabIndex = Index
   Index = Index + 1
   mskOrg.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index
   Index = Index + 1
   txtDocNo.TabIndex = Index
   Index = Index + 1
   cboType.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdSelect.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtYear.Enabled = True
   txtYear.TabStop = True
   txtYear.alignment = vbCenter
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   txtYear.MaxValue = 0
   
   mskOrg.Mask = gConstOrg
   If gUser.IsOrgCenter Then
      mskOrg.Enabled = True
      cmdOrg.Enabled = True
   Else
      mskOrg.Enabled = False
      cmdOrg.Enabled = False
   End If
   cmdOrg.TabStop = True
   
   txtOrgName.Enabled = False
   txtOrgName.TabStop = False
   txtOrgName.alignment = vbLeftJustify
   
   txtDocNo.Enabled = True
   txtDocNo.TabStop = True
   txtDocNo.alignment = vbLeftJustify
   txtDocNo.InputStyle = eNormal
   txtDocNo.MaxLength = 20
   txtDocNo.MaxValue = 0
   
   mskDate(0).Enabled = True
   mskDate(0).TabStop = True
   mskDate(0).Mask = gConstMskDateFormat
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(0).TabStop = True
   
   mskDate(1).Enabled = True
   mskDate(1).TabStop = True
   mskDate(1).Mask = gConstMskDateFormat
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).TabStop = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

   m_CANCEL = True
   
   txtYear.Text = gUser.Default_Budget_Year
   
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   cboType.Clear
   cboType.AddItem MAPPING_RCP
   cboType.AddItem MAPPING_CN
   cboType.AddItem "ทั้งหมด"
   cboType.listindex = 2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initData")
   err.Raise gErrhandler.LastErrNo, "initData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบแจ้งหนี้ / เพิ่มหนี้", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่หนังสือ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินแจ้งหนี้", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Mapping/ชำระ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้บันทึก", 4, jgexAlignLeft)
      
   m_TotalWidth = 15
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.C_COUNT)
      
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim eERR As Enum_ErrorType
   
   If Not AccValidate_BudgetYear(txtYear.Text, lblYear.Caption, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Org_Ex(mskOrg, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtDocNo.Text, lblDocNo.Caption, 1, 20, False) Then
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblDateFrom.Caption, lblDateFrom.Caption & " (" & lblDateTo.Caption & ")", False, False, False, eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(0).Visible And mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
      Else
         If mskDate(1).Visible And mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sORG_ID As String
   Dim sBUDGET_YEAR As String
   Dim sDOC_NO As String
   Dim sRCP_NO As String
   Dim sMAPPING_DATE_FROM As String
   Dim sMAPPING_DATE_TO As String
   Dim sMAPPING_TYPE As String
   
   LoadData = False

   mCArray.Clear
   
   sORG_ID = mskOrg.tag
   sBUDGET_YEAR = txtYear.Text
   sDOC_NO = txtDocNo.Text
   sMAPPING_DATE_FROM = DateDMY2YMD(mskDate(0).Text)
   sMAPPING_DATE_TO = DateDMY2YMD(mskDate(1).Text)
   
   Select Case cboType.Text
      Case MAPPING_RCP
         sMAPPING_TYPE = MAPPING_RCP_TYPE
      Case MAPPING_CN
         sMAPPING_TYPE = MAPPING_CN_TYPE
      Case Else
         sMAPPING_TYPE = ""
   End Select
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   
   If sDOC_NO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   End If
   
   If sRCP_NO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", sRCP_NO) Then GoTo BEFORE_EXIT
   End If
   
   If sMAPPING_DATE_FROM <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "MAPPING_DATE_FROM", sMAPPING_DATE_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If sMAPPING_DATE_TO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "MAPPING_DATE_TO", sMAPPING_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If sMAPPING_TYPE <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "MAPPING_TYPE", sMAPPING_TYPE) Then GoTo BEFORE_EXIT
   End If
               
   If Not modUtil.CallService(gSaSc, "A2_LstMapInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData
   With cls

      If Not .Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If
   
      Call .SetValue(COL.C_MAPPING_DATE, "MAPPING_DATE")
      Call .SetValue(COL.C_DOC_NO, "DOC_NO")
      Call .SetValue(COL.C_RECORDER_NAME, "RECORDER_NAME")
      Call .SetValue(COL.C_MAPPING_ID, "MAPPING_ID")
      Call .SetValue(COL.C_SK_DOC_NO, "SK_DOC_NO")
      Call .SetValue(COL.C_SK_DOC_DATE, "SK_DOC_DATE")
      Call .SetValue(COL.C_INV_AMT, "INV_AMT")
      Call .SetValue(COL.C_MAP_AMT, "MAP_AMT")
      Call .SetValue(COL.C_MAPPING_TYPE, "MAPPING_TYPE")

      For i = 1 To RowCount
         pData(COL.C_MAPPING_DATE) = ThaiDate(.GetValue(COL.C_MAPPING_DATE))
         pData(COL.C_DOC_NO) = .GetValue(COL.C_DOC_NO)
         pData(COL.C_RECORDER_NAME) = .GetValue(COL.C_RECORDER_NAME)
         pData(COL.C_MAPPING_ID) = .GetValue(COL.C_MAPPING_ID)
         pData(COL.C_SK_DOC_NO) = .GetValue(COL.C_SK_DOC_NO)
         pData(COL.C_SK_DOC_DATE) = ThaiDate(.GetValue(COL.C_SK_DOC_DATE))
         pData(COL.C_INV_AMT) = Format_Number(.GetValue(COL.C_INV_AMT))
         pData(COL.C_MAP_AMT) = Format_Number(.GetValue(COL.C_MAP_AMT))
         pData(COL.C_MAPPING_TYPE) = .GetValue(COL.C_MAPPING_TYPE)
      
         If pData(COL.C_MAPPING_TYPE) = MAPPING_RCP_TYPE Then
            pData(COL.C_MAPPING_TYPE) = MAPPING_RCP
         ElseIf pData(COL.C_MAPPING_TYPE) = MAPPING_CN_TYPE Then
            pData(COL.C_MAPPING_TYPE) = MAPPING_CN
         End If
      
         mCArray.Add pData
      Next i
   
   End With

   LoadData = True

BEFORE_EXIT:
   Set cls = Nothing
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SelectData()
On Error GoTo ErrHandle

   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   m_MAPPING_ID = mCArray(grdData.row, COL.C_MAPPING_ID)
   m_ORG_ID = mskOrg.tag
   m_BUDGET_YEAR = txtYear.Text
   m_CANCEL = False
   
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition
   mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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
      GoTo BEFORE_EXIT
   End If

   If Not LoadData Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mLock.UnlockUI
   If grdData.Visible And grdData.Enabled Then
      grdData.SetFocus
   End If
   cmdSelect.Enabled = True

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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Call SelectData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call initGrid
   Call SetProperty
   Call SetTabIndex
   Call InitData

   Call CenterForm(Me)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If gUser.IsOrgCenter Then
      cmdOrg.Enabled = True
   Else
      cmdOrg.Enabled = False
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Button ====================================

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsOrg
   
   If Not OnCmdOrgClick(mskOrg, txtOrgName, cls) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_CANCEL = True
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

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call SelectData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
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

Private Sub mskOrg_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   mskOrg.tag = ""
   txtOrgName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOrg_Acc(cls, mskOrg) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name
   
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

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

