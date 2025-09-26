VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS405 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7170
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7170
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin EMS.uEMSPrintSearch ctlPrintSearch 
      Height          =   495
      Left            =   30
      TabIndex        =   16
      Top             =   6555
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   873
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1125
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11715
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1770
         TabIndex        =   13
         Top             =   270
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2520
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   630
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   6900
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   630
         Width           =   375
      End
      Begin VB.CommandButton cmdClearCon 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   10320
         TabIndex        =   5
         Top             =   630
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   10320
         TabIndex        =   4
         Top             =   220
         Width           =   1215
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Left            =   3870
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   270
         Width           =   1815
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   1
         Left            =   6150
         TabIndex        =   7
         Top             =   630
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   0
         Left            =   1770
         TabIndex        =   8
         Top             =   630
         Width           =   720
         _ExtentX        =   1270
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
         Left            =   2910
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   630
         Width           =   2775
         _ExtentX        =   4895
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   1
         Left            =   7290
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   630
         Width           =   2775
         _ExtentX        =   4895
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
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   765
         TabIndex        =   12
         Top             =   330
         Width           =   870
      End
      Begin VB.Label lblOrgCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   5840
         TabIndex        =   11
         Top             =   690
         Width           =   180
      End
      Begin VB.Label lblOrgCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   390
         TabIndex        =   10
         Top             =   690
         Width           =   1260
      End
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เดือน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3360
         TabIndex        =   9
         Top             =   330
         Width           =   390
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10485
      TabIndex        =   1
      Top             =   6620
      Width           =   1215
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5355
      Left            =   0
      TabIndex        =   17
      Top             =   1150
      Width           =   11700
      _ExtentX        =   20638
      _ExtentY        =   9446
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
      FormatStyle(1)  =   "frmACCS405.frx":0000
      FormatStyle(2)  =   "frmACCS405.frx":015C
      FormatStyle(3)  =   "frmACCS405.frx":020C
      FormatStyle(4)  =   "frmACCS405.frx":02C0
      FormatStyle(5)  =   "frmACCS405.frx":0398
      FormatStyle(6)  =   "frmACCS405.frx":0450
      FormatStyle(7)  =   "frmACCS405.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS405.frx":0550
   End
End
Attribute VB_Name = "frmACCS405"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS405"
Private Const SCREEN_ID = "ACCS405"
Private Const TITLE_NAME = "ตรวจสอบทะเบียนคุมสินทรัพย์กลุ่มวัสดุคงเหลือ (อะไหล่)"
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private Enum GCOL
   C_ORDER
   C_ORG_NAME
   C_PART_TYPE_NAME
   C_PART_TYPE_CODE
   C_EXP_ACC_CODE
   C_ASSET_ACC_CODE
   C_PART_CODE
   C_PART_NAME
   C_MAKE_NAME
   C_BAL_QUANTITY
   C_REC_QUANTITY
   C_PAY_QUANTITY
   C_QUANTITY
   C_UNIT_PRICE
   C_TOTAL_PRICE
   C_PART_SIZE
   C_UNIT_SHORT_NAME
   C_COUNT
End Enum

Private MainMode As Enum_ScrMode

Private mCOrg As clsOrg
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภท", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชีค่าใช้จ่าย", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชีสินทรัพย์", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดยกมา", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รับมา", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายไป", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 2, jgexAlignRight)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขนาด", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   
   m_TotalWidth = 17
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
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
Dim sServiceName As String

Dim sBudgetYear As String
Dim sMonth As String

Dim sOrgCodeFrom As String
Dim sOrgCodeTo As String

Dim pData() As String
Dim cls As clsPipeData
Dim rowCount As Integer

Dim i As Integer

LoadData = False

   mCArray.Clear
   mCGridEx.Rebind
   
   sServiceName = "A4_SrhAssetPart"
   
   sBudgetYear = Trim$(txtBudgetYear.Text)
   Call GetIndexOfCboBudgetMonth(cboMonth, sMonth)
   sOrgCodeFrom = Unformat_Org(mskOrgCode(0))
   sOrgCodeTo = Unformat_Org(mskOrgCode(1))
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   
   If Not sMonth = "" And val(sMonth) <> 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "MONTH", sMonth) Then GoTo BEFORE_EXIT
   End If
   
   If Not sOrgCodeFrom = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", sOrgCodeFrom) Then GoTo BEFORE_EXIT
   End If
   
   If Not sOrgCodeTo = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", sOrgCodeTo) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   rowCount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      Call .init(gSaSc, ColumnPipe, rowCount, GCOL.C_COUNT, rcode)
   
      Call .SetValue(GCOL.C_ORDER, "ORDER")
      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(GCOL.C_PART_CODE, "PART_CODE")
      Call .SetValue(GCOL.C_PART_NAME, "PART_NAME")
      Call .SetValue(GCOL.C_PART_TYPE_CODE, "PART_TYPE_CODE")
      Call .SetValue(GCOL.C_EXP_ACC_CODE, "EXP_ACC_CODE")
      Call .SetValue(GCOL.C_ASSET_ACC_CODE, "ASSET_ACC_CODE")
      Call .SetValue(GCOL.C_PART_TYPE_NAME, "PART_TYPE_NAME")
      Call .SetValue(GCOL.C_MAKE_NAME, "MAKE_NAME")
      Call .SetValue(GCOL.C_BAL_QUANTITY, "BAL_QUANTITY")
      Call .SetValue(GCOL.C_REC_QUANTITY, "REC_QUANTITY")
      Call .SetValue(GCOL.C_PAY_QUANTITY, "PAY_QUANTITY")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(GCOL.C_TOTAL_PRICE, "TOTAL_PRICE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_PART_SIZE, "PART_SIZE")
      
      For i = 0 To rowCount - 1
         pData(GCOL.C_ORDER) = i + 1
         pData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)
         pData(GCOL.C_PART_CODE) = .GetValue(GCOL.C_PART_CODE)
         pData(GCOL.C_PART_NAME) = .GetValue(GCOL.C_PART_NAME)
         pData(GCOL.C_PART_TYPE_CODE) = .GetValue(GCOL.C_PART_TYPE_CODE)
         pData(GCOL.C_EXP_ACC_CODE) = .GetValue(GCOL.C_EXP_ACC_CODE)
         pData(GCOL.C_ASSET_ACC_CODE) = .GetValue(GCOL.C_ASSET_ACC_CODE)
         pData(GCOL.C_PART_TYPE_NAME) = .GetValue(GCOL.C_PART_TYPE_NAME)
         pData(GCOL.C_MAKE_NAME) = .GetValue(GCOL.C_MAKE_NAME)
         pData(GCOL.C_BAL_QUANTITY) = .GetValue(GCOL.C_BAL_QUANTITY)
         pData(GCOL.C_REC_QUANTITY) = .GetValue(GCOL.C_REC_QUANTITY)
         pData(GCOL.C_PAY_QUANTITY) = .GetValue(GCOL.C_PAY_QUANTITY)
         pData(GCOL.C_QUANTITY) = .GetValue(GCOL.C_QUANTITY)
         pData(GCOL.C_UNIT_PRICE) = Format_Number(.GetValue(GCOL.C_UNIT_PRICE))
         pData(GCOL.C_TOTAL_PRICE) = Format_Number(.GetValue(GCOL.C_TOTAL_PRICE))
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_PART_SIZE) = .GetValue(GCOL.C_PART_SIZE)
         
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

Private Function validateData() As Boolean
On Error GoTo ErrHandle
Dim i As Integer
Dim WhichErr As Enum_ErrorType
validateData = False
   
   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtBudgetYear.Text)) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   For i = 0 To 1
      If Not Trim$(mskOrgCode(i).Text) = gConstOrgAddressFormat Then
         If Not GetOrg_Acc(mCOrg, mskOrgCode(i)) Then
            mLock.UnlockUI
            If mskOrgCode(i).Visible And mskOrgCode(i).Enabled Then
               mskOrgCode(i).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         txtOrgName(i).Text = mCOrg.org_name
      End If
   Next i
   
   If Not AccValidate_Org_FromTo_Ex(mskOrgCode(0), txtOrgName(0), _
                                    mskOrgCode(1), txtOrgName(1), _
                                    lblOrgCode(0), lblOrgCode(1), _
                                    False, False, WhichErr) Then
      Select Case WhichErr
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskOrgCode(0).Visible And mskOrgCode(0).Enabled Then
               mskOrgCode(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskOrgCode(1).Visible And mskOrgCode(1).Enabled Then
               mskOrgCode(1).SetFocus
            End If
            GoTo BEFORE_EXIT
      End Select
   End If

validateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, gMaxLengthBudgetYear)
   Call SetCtrlProperty(cboMonth, i)
   
   Call SetMskEdBoxProperty(mskOrgCode(0), i, gConstOrgAddressMask)
   Call SetCtrlProperty(cmdFindOrg(0), i)
   Call SetSmartTextBoxProperty(txtOrgName(0), i, True)
   
   Call SetMskEdBoxProperty(mskOrgCode(1), i, gConstOrgAddressMask)
   Call SetCtrlProperty(cmdFindOrg(1), i)
   Call SetSmartTextBoxProperty(txtOrgName(1), i, True)
   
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

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         ctlPrintSearch.Enabled = False
      Case Ready
         ctlPrintSearch.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub cboMonth_Change()
On Error GoTo ErrHandle

   MainMode = Initial
   Call SetLocalMode(MainMode)
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Click()
On Error GoTo ErrHandle

   MainMode = Initial
   Call SetLocalMode(MainMode)
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle

   MainMode = Initial
   Call SetLocalMode(MainMode)
   Call ClearGrid
   Call ClearCondition

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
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

Private Sub cmdFindOrg_Click(Index As Integer)
On Error GoTo ErrHandle

   If Not OnCmdOrgClick(mskOrgCode(Index), txtOrgName(Index), mCOrg) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_Click")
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
   
   MainMode = Initial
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

Private Sub ctlPrintSearch_BeforePrint()
On Error GoTo ErrHandle
Dim pCondition As String
Dim sFormat As String
sFormat = "^35|<105|>80|^50|^50|^60|<80|<160|>80|>50|>50|>50|>80|>80>|>60|>60|>60;"

   If Len(Trim$(txtBudgetYear.Text)) = 4 Then
      If pCondition <> "" Then
         pCondition = pCondition & ", "
      End If
      pCondition = pCondition & lblBudgetYear.Caption & " : " & txtBudgetYear.Text
   End If
   
   If Not Trim$(cboMonth.Text) = "" Then
      If pCondition <> "" Then
         pCondition = pCondition & ", "
      End If
      pCondition = pCondition & lblMonth.Caption & " : " & cboMonth.Text
   End If
   
   If Not mskOrgCode(0).Text = gConstOrgAddressFormat Then
      If pCondition <> "" Then
         pCondition = pCondition & ", "
      End If
      pCondition = pCondition & lblOrgCode(0).Caption & " : " & mskOrgCode(0).Text & "-" & txtOrgName(0).Text
   End If
   
   If Not mskOrgCode(1).Text = gConstOrgAddressFormat Then
      If pCondition <> "" Then
         pCondition = pCondition & " "
      End If
      pCondition = pCondition & lblOrgCode(1).Caption & " : " & mskOrgCode(1).Text & "-" & txtOrgName(1).Text
   End If

   ctlPrintSearch.ReportCondition = pCondition
   
   ctlPrintSearch.UseDefault = False
   ctlPrintSearch.FontSize = 10
   ctlPrintSearch.HeaderFormat = Replace(Replace(sFormat, ">", "^"), "<", "^")
   ctlPrintSearch.DataFormat = sFormat
   ctlPrintSearch.MarginLeft = 700
   ctlPrintSearch.MarginRight = 700
   ctlPrintSearch.GridData = grdData
   ctlPrintSearch.DGrd = mCGridEx
   ctlPrintSearch.GridArr = mCArray
   ctlPrintSearch.ReportName = TITLE_NAME
   ctlPrintSearch.SCREEN_NO = SCREEN_ID
   ctlPrintSearch.PrintColumn = GCOL.C_COUNT
   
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
   Set mCOrg = New clsOrg
   
   Me.tag = SCREEN_ID
   cmdSearch.tag = "SEARCH"

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty
   Call LoadComboBudgetMonth(cboMonth, , True)
   
   MainMode = Initial
   Call SetLocalMode(MainMode)
   
   ctlPrintSearch.ReportName = TITLE_NAME
   ctlPrintSearch.SCREEN_NO = SCREEN_ID
  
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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set mCOrg = Nothing
   Set frmACCS405 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle

   txtBudgetYear.Text = ""
   cboMonth.listindex = -1
   
   mskOrgCode(0).Text = gConstOrgAddressFormat
   mskOrgCode(1).Text = gConstOrgAddressFormat
   
   txtOrgName(0).Text = ""
   txtOrgName(1).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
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

Private Sub mskOrgCode_Change(Index As Integer)
On Error GoTo ErrHandle
   
   MainMode = Initial
   Call SetLocalMode(MainMode)
   Call ClearGrid
   
   txtOrgName(Index).Text = ""
   
   If Index = 0 Then
      txtOrgName(1).Text = ""
      mskOrgCode(1).Text = gConstOrgAddressFormat
   End If
   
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

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(mCOrg, mskOrgCode(Index)) Then
      mskOrgCode(Index).Text = gConstOrgAddressFormat
      mLock.UnlockUI
      If mskOrgCode(Index).Visible And mskOrgCode(Index).Enabled Then
         mskOrgCode(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName(Index).Text = mCOrg.org_name

BEFORE_EXIT:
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

   MainMode = Initial
   Call SetLocalMode(MainMode)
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
