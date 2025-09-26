VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS404 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7170
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11925
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7170
   ScaleWidth      =   11925
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin EMS.uEMSPrintSearch ctlPrintSearch 
      Height          =   495
      Left            =   30
      TabIndex        =   23
      Top             =   6600
      Width           =   8145
      _ExtentX        =   14367
      _ExtentY        =   873
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1485
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   11715
      Begin VB.CommandButton cmdFindDohNo 
         Caption         =   "..."
         Height          =   315
         Left            =   7680
         Style           =   1  'Graphical
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdReceiveDate 
         Height          =   315
         Index           =   1
         Left            =   5280
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   980
         Width           =   375
      End
      Begin VB.CommandButton cmdReceiveDate 
         Height          =   315
         Index           =   0
         Left            =   3220
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   980
         Width           =   375
      End
      Begin VB.CommandButton cmdFindEqTypeCode 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   7060
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   615
         Width           =   375
      End
      Begin VB.CommandButton cmdFindEqTypeCode 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2760
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   615
         Width           =   375
      End
      Begin VB.CommandButton cmdClearCon 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   10360
         TabIndex        =   3
         Top             =   640
         Width           =   1180
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   10360
         TabIndex        =   2
         Top             =   240
         Width           =   1180
      End
      Begin EMS.SmartTextBox txtEqTypeName 
         Height          =   315
         Index           =   0
         Left            =   3160
         TabIndex        =   7
         Top             =   615
         Width           =   2790
         _ExtentX        =   4921
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEqTypeCode 
         Height          =   315
         Index           =   1
         Left            =   6370
         TabIndex        =   8
         Top             =   615
         Width           =   680
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtEqTypeName 
         Height          =   315
         Index           =   1
         Left            =   7460
         TabIndex        =   9
         Top             =   615
         Width           =   2790
         _ExtentX        =   4921
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskReceiveDate 
         Height          =   315
         Index           =   1
         Left            =   4110
         TabIndex        =   14
         Top             =   980
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDohNo 
         Height          =   315
         Left            =   6370
         TabIndex        =   18
         Top             =   240
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtEqTypeCode 
         Height          =   315
         Index           =   0
         Left            =   2060
         TabIndex        =   20
         Top             =   615
         Width           =   680
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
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
      Begin MSMask.MaskEdBox mskReceiveDate 
         Height          =   315
         Index           =   0
         Left            =   2060
         TabIndex        =   21
         Top             =   980
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   2060
         TabIndex        =   22
         Top             =   240
         Width           =   680
         _ExtentX        =   1191
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.Label lblDohNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4720
         TabIndex        =   19
         Top             =   300
         Width           =   1560
      End
      Begin VB.Label lblReceiveDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   3800
         TabIndex        =   16
         Top             =   1040
         Width           =   180
      End
      Begin VB.Label lblReceiveDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   1110
         TabIndex        =   15
         Top             =   1040
         Width           =   885
      End
      Begin VB.Label lblTypeCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   6100
         TabIndex        =   11
         Top             =   675
         Width           =   180
      End
      Begin VB.Label lblTypeCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสประเภทเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   10
         Top             =   675
         Width           =   1755
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1125
         TabIndex        =   4
         Top             =   300
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10520
      TabIndex        =   0
      Top             =   6585
      Width           =   1180
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5040
      Left            =   0
      TabIndex        =   24
      Top             =   1500
      Width           =   11700
      _ExtentX        =   20638
      _ExtentY        =   8890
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
      FormatStyle(1)  =   "frmACCS404.frx":0000
      FormatStyle(2)  =   "frmACCS404.frx":015C
      FormatStyle(3)  =   "frmACCS404.frx":020C
      FormatStyle(4)  =   "frmACCS404.frx":02C0
      FormatStyle(5)  =   "frmACCS404.frx":0398
      FormatStyle(6)  =   "frmACCS404.frx":0450
      FormatStyle(7)  =   "frmACCS404.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS404.frx":0550
   End
End
Attribute VB_Name = "frmACCS404"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS404"
Private Const SCREEN_ID = "ACCS404"
Private Const TITLE_NAME = "ตรวจสอบทะเบียนคุมสินทรัพย์ กลุ่มเครื่องจักรกล"

Private Enum GCOL
   C_ORDER = 0
   C_ORG_NAME
   C_DOH_NO
   C_EQ_TYPE_NAME
   C_EQ_MAKE_NAME
   C_EQ_MODEL_NAME
   C_RECEIPT_DATE
   C_COST
   C_ECO_LIFE_DOH
   C_BUDGET_EQUIP_TYPE
   C_COUNT
End Enum

Private MainMode As Enum_ScrMode

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่นเครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน", 3, jgexAlignRight)

   m_TotalWidth = 21
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(9)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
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
Dim sServiceName As String

Dim i As Integer
Dim cls As clsPipeData

Dim sBudgetYear As String
Dim sReceiveDateFr As String
Dim sReceiveDateTo As String
Dim sEQTypeCodeFR As String
Dim sEQTypeCodeTO As String
Dim sDohNo As String

LoadData = False

   mCArray.Clear
   mCGridEx.Rebind
   
   sServiceName = "A4_SrhAssetEquip"
   
   sBudgetYear = txtBudgetYear.Text
   sReceiveDateFr = DateDMY2YMD(mskReceiveDate(0).Text)
   sReceiveDateTo = DateDMY2YMD(mskReceiveDate(1).Text)
   sEQTypeCodeFR = txtEqTypeCode(0).Text
   sEQTypeCodeTO = txtEqTypeCode(1).Text
   sDohNo = IIf(mskDohNo.Text = gConstMachineFormat9, "", Unformat_DOH_NO(mskDohNo.Text))
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_RECEIPT_DATE", sReceiveDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_RECEIPT_DATE", sReceiveDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_EQ_TYPE_CODE", sEQTypeCodeFR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_EQ_TYPE_CODE", sEQTypeCodeTO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDohNo) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   rowCount = SASDGetValue(gSaSc, rcode, row_count)
   
   Set cls = New clsPipeData
   ReDim pData(GCOL.C_COUNT) As String
   
   With cls
      Call .init(gSaSc, ColumnPipe, rowCount, GCOL.C_COUNT, rcode)
   
      Call .SetValue(GCOL.C_ORDER, "ORDER")
      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(GCOL.C_DOH_NO, "DOH_NO")
      Call .SetValue(GCOL.C_EQ_TYPE_NAME, "EQ_TYPE_NAME")
      Call .SetValue(GCOL.C_EQ_MAKE_NAME, "EQ_MAKE_NAME")
      Call .SetValue(GCOL.C_EQ_MODEL_NAME, "EQ_MODEL_NAME")
      Call .SetValue(GCOL.C_RECEIPT_DATE, "RECEIPT_DATE")
      Call .SetValue(GCOL.C_COST, "COST")
      Call .SetValue(GCOL.C_ECO_LIFE_DOH, "ECO_LIFE_DOH")
      
      Call .SetValue(GCOL.C_BUDGET_EQUIP_TYPE, "BUDGET_EQUIP_TYPE")
      
      For i = 0 To rowCount - 1
         pData(GCOL.C_ORDER) = i + 1
         pData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)
         
         pData(GCOL.C_BUDGET_EQUIP_TYPE) = .GetValue(GCOL.C_BUDGET_EQUIP_TYPE)
         
         pData(GCOL.C_DOH_NO) = Format_Machine(.GetValue(GCOL.C_DOH_NO), , pData(GCOL.C_BUDGET_EQUIP_TYPE))
         pData(GCOL.C_EQ_TYPE_NAME) = .GetValue(GCOL.C_EQ_TYPE_NAME)
         pData(GCOL.C_EQ_MAKE_NAME) = .GetValue(GCOL.C_EQ_MAKE_NAME)
         pData(GCOL.C_EQ_MODEL_NAME) = .GetValue(GCOL.C_EQ_MODEL_NAME)
         pData(GCOL.C_RECEIPT_DATE) = ThaiDate(.GetValue(GCOL.C_RECEIPT_DATE))
         pData(GCOL.C_COST) = Format_Number(.GetValue(GCOL.C_COST))
         pData(GCOL.C_ECO_LIFE_DOH) = .GetValue(GCOL.C_ECO_LIFE_DOH)
         
         mCArray.Add pData
      Next i
   End With
   
   mCGridEx.Rebind
   Set cls = Nothing

LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case initial
         ctlPrintSearch.Enabled = False
         grdData.Enabled = False
      Case Ready
         ctlPrintSearch.Enabled = True
         grdData.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, gMaxLengthBudgetYear)
   
   Call SetMskEdBoxProperty(mskDohNo, i, gConstMachineMask9)
   
   Call SetSmartTextBoxProperty(txtEqTypeCode(0), i, , eNumberOnly, gMaxLengthEQTypeCode)
   Call SetCtrlProperty(cmdFindEqTypeCode(0), i)
   Call SetSmartTextBoxProperty(txtEqTypeName(0), i, True)
   
   Call SetSmartTextBoxProperty(txtEqTypeCode(1), i, , eNumberOnly, gMaxLengthEQTypeCode)
   Call SetCtrlProperty(cmdFindEqTypeCode(1), i)
   Call SetSmartTextBoxProperty(txtEqTypeName(1), i, True)
   
   Call SetMskEdBoxProperty(mskReceiveDate(0), i, gConstMskDateFormat)
   Call SetCtrlProperty(cmdReceiveDate(0), i)
   
   Call SetMskEdBoxProperty(mskReceiveDate(1), i, gConstMskDateFormat)
   Call SetCtrlProperty(cmdReceiveDate(1), i)
   
   Call SetCtrlProperty(cmdFindDohNo, i)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClearCon, i)
   
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(ctlPrintSearch, i)
   
   ctlPrintSearch.SCREEN_NO = SCREEN_ID
   
   Call SetCtrlProperty(cmdExit, i)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Function validateData() As Boolean
On Error GoTo ErrHandle

   Dim enErrType As Enum_ErrorType

   validateData = False

'   If Trim$(txtBudgetYear.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
'         txtBudgetYear.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   Else
'      If Len(Trim$(txtBudgetYear.Text)) <> 4 Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
'         txtBudgetYear.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'      End If
'   End If
   
   If Not AccValidate_BudgetYear(txtBudgetYear.Text, , True) Then
      mLock.UnlockUI
      Call CtrlSetFocus(txtBudgetYear)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtEqTypeCode(0), txtEqTypeCode(1), lblTypeCode(0) & " (จาก)", lblTypeCode(0) & " (ถึง)", , , , enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(txtEqTypeCode(0), txtEqTypeCode(1), enErrType)
      GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(txtEqTypeCode(0).Text) = "" Then
      If Not GetEqTypeCode_Acc(txtEqTypeCode(0), txtEqTypeName(0)) Then GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(txtEqTypeCode(1).Text) = "" Then
      If Not GetEqTypeCode_Acc(txtEqTypeCode(1), txtEqTypeName(1)) Then GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskReceiveDate(0), mskReceiveDate(1), lblReceiveDate(0), lblReceiveDate(1), , , , enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskReceiveDate(0), mskReceiveDate(1), enErrType)
      GoTo BEFORE_EXIT
   End If
   
   validateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub ClearCon()
On Error GoTo ErrHandle

   txtBudgetYear.Text = ""
   txtEqTypeCode(0).Text = ""
   txtEqTypeCode(1).Text = ""
   
   mskReceiveDate(0).Text = gConstMskDate
   mskReceiveDate(1).Text = gConstMskDate
   
   mskDohNo.Text = gConstMachineFormat9

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCon")
   Err.Raise gErrhandler.LastErrNo, "ClearCon", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle

   Call ClearCon
   Call ClearGrid
   
   MainMode = initial
   Call SetLocalMode(MainMode)
   
   txtBudgetYear.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReceiveDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskReceiveDate(Index))
   If mskReceiveDate(Index).Visible And mskReceiveDate(Index).Enabled Then
      mskReceiveDate(Index).SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdReceiveDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ctlPrintSearch_BeforePrint()
On Error GoTo ErrHandle
Dim pCondition As String
Dim sFormat As String
sFormat = "^35|<105|<80|<160|>80|>80|>50|>50|>50|>80|>80>|>60|>60|>60;"

   If Len(Trim$(txtBudgetYear.Text)) = 4 Then
      If pCondition <> "" Then
         pCondition = pCondition & ", "
      End If
      pCondition = pCondition & lblBudgetYear.Caption & " : " & txtBudgetYear.Text
   End If
   
   If Not Trim$(mskReceiveDate(0).Text) = gConstMskDate Then
      If pCondition <> "" Then
         pCondition = pCondition & ", "
      End If
      pCondition = pCondition & lblReceiveDate(0).Caption & " : " & mskReceiveDate(1).Text
      
      If Not Trim$(mskReceiveDate(1).Text) = gConstMskDate Then
         pCondition = pCondition & Space(1) & lblReceiveDate(1).Caption & " " & mskReceiveDate(1).Text
      End If
   End If
   
   If Not Trim$(txtEqTypeCode(0).Text) = "" Then
      If pCondition <> "" Then
         pCondition = pCondition & ", "
      End If
      pCondition = pCondition & lblTypeCode(0).Caption & " : " & txtEqTypeCode(0).Text & Space(1) & txtEqTypeName(0).Text
      
      If Not Trim$(txtEqTypeCode(1).Text) = "" Then
         pCondition = pCondition & Space(1) & lblTypeCode(1).Caption & " " & txtEqTypeCode(1).Text & Space(1) & txtEqTypeName(1).Text
      End If
   End If
   
   If Not Trim$(mskDohNo.Text) = gConstMachineFormat9 Then
      If pCondition <> "" Then
         pCondition = pCondition & ", "
      End If
      pCondition = pCondition & lblDohNo.Caption & Space(1) & mskDohNo.Text
   End If
   
   ctlPrintSearch.ReportCondition = pCondition
   
   ctlPrintSearch.UseDefault = False
   ctlPrintSearch.FontSize = 10

   ctlPrintSearch.MarginLeft = 700
   ctlPrintSearch.MarginRight = 700
   
   ctlPrintSearch.GridData = grdData
   ctlPrintSearch.DGrd = mCGridEx
   ctlPrintSearch.GridArr = mCArray
   ctlPrintSearch.ReportName = TITLE_NAME
   ctlPrintSearch.SCREEN_NO = SCREEN_ID
   ctlPrintSearch.PrintColumn = mCGridEx.ColumnCount
   
   Call ctlPrintSearch.ReadyPrint

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintSearch_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDohNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
   MainMode = initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDohNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDohNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskReceiveDate_Change(Index As Integer)
On Error GoTo ErrHandle

   MainMode = initial
   Call ClearGrid
   
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskReceiveDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskReceiveDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskReceiveDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskReceiveDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
   MainMode = initial
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_Change(Index As Integer)
On Error GoTo ErrHandle

   txtEqTypeName(Index).Text = ""

   Call ClearGrid
   
   MainMode = initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEqTypeCode(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If txtEqTypeCode(Index).Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblTypeCode(Index).Caption) & IIf(Index = 1, " (" & lblTypeCode(0).Caption & ")", ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEqTypeCode(Index).Visible And txtEqTypeCode(Index).Enabled Then
         txtEqTypeCode(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not GetEqTypeCode_Acc(txtEqTypeCode(Index), txtEqTypeName(Index)) Then
      txtEqTypeCode(Index).Text = ""
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindDohNo_Click()
On Error GoTo ErrHandle

   If Not OnClickSearchDohNO(mskDohNo) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindDohNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindEqTypeCode_Click(Index As Integer)
On Error GoTo ErrHandle

   Call OnClickSearchEQTypeCode_Acc(txtEqTypeCode(Index), txtEqTypeName(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindEqTypeCode_Click")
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

   MainMode = initial
   Call SetLocalMode(MainMode)

   If Not validateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetLocalMode(MainMode)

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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdSearch.tag = "SEARCH"

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty
   
   MainMode = initial
   Call ClearGrid
   Call SetLocalMode(MainMode)
  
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmACCS404 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub
