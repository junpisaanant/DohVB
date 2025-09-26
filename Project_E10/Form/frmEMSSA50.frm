VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA50 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสารการปรับยอดคงเหลือ"
   ClientHeight    =   5805
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8205
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5805
   ScaleWidth      =   8205
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2025
      Left            =   60
      TabIndex        =   7
      Top             =   60
      Width           =   8055
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2565
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   195
         Width           =   3880
         _ExtentX        =   6853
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   1410
         TabIndex        =   29
         Top             =   195
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Left            =   2205
         Style           =   1  'Graphical
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   195
         Width           =   330
      End
      Begin VB.OptionButton optAdjustTypeA 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ทั้งหมด"
         Height          =   255
         Left            =   2685
         TabIndex        =   25
         Top             =   1620
         Width           =   855
      End
      Begin VB.OptionButton optAdjustTypeR 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รับ"
         Height          =   255
         Left            =   1410
         TabIndex        =   24
         Top             =   1620
         Value           =   -1  'True
         Width           =   525
      End
      Begin VB.OptionButton optAdjustTypeP 
         BackColor       =   &H00FFFFFF&
         Caption         =   "จ่าย"
         Height          =   255
         Left            =   1995
         TabIndex        =   23
         Top             =   1620
         Width           =   735
      End
      Begin VB.ComboBox cboDocStatus 
         Height          =   315
         Left            =   4260
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1575
         Width           =   2235
      End
      Begin VB.CommandButton cmdFindMatCode 
         Caption         =   "..."
         Height          =   300
         Left            =   6135
         TabIndex        =   22
         Top             =   540
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   3
         Left            =   5355
         Style           =   1  'Graphical
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1230
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   2490
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1230
         Width           =   375
      End
      Begin VB.CommandButton cmdClearCon 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6540
         TabIndex        =   4
         Top             =   540
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6540
         TabIndex        =   3
         Top             =   180
         Width           =   1335
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2490
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   900
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5355
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   900
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1410
         TabIndex        =   1
         Top             =   900
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1410
         TabIndex        =   0
         Top             =   540
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   4275
         TabIndex        =   2
         Top             =   900
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   1410
         TabIndex        =   31
         Top             =   1230
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   3
         Left            =   4275
         TabIndex        =   32
         Top             =   1230
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtMatCode 
         Height          =   315
         Left            =   4275
         TabIndex        =   20
         Top             =   540
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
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
      Begin VB.Label lblDocStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3735
         TabIndex        =   17
         Top             =   1635
         Width           =   465
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   90
         TabIndex        =   30
         Top             =   255
         Width           =   1260
      End
      Begin VB.Label lblAdjustType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปรับยอด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   720
         TabIndex        =   26
         Top             =   1605
         Width           =   600
      End
      Begin VB.Label lblMatCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3225
         TabIndex        =   21
         Top             =   600
         Width           =   960
      End
      Begin VB.Label lblAdjustDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4020
         TabIndex        =   19
         Top             =   1290
         Width           =   180
      End
      Begin VB.Label lblAdjustDateFr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับยอด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   435
         TabIndex        =   18
         Top             =   1290
         Width           =   915
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   465
         TabIndex        =   12
         Top             =   600
         Width           =   885
      End
      Begin VB.Label lblDocDateFr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   510
         TabIndex        =   11
         Top             =   960
         Width           =   840
      End
      Begin VB.Label lblDocDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4020
         TabIndex        =   10
         Top             =   960
         Width           =   180
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   5340
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6840
      TabIndex        =   6
      Top             =   5340
      Width           =   1230
   End
   Begin GridEX20.GridEX GrdData 
      Height          =   3135
      Left            =   60
      TabIndex        =   13
      Top             =   2130
      Width           =   8070
      _ExtentX        =   14235
      _ExtentY        =   5530
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSSA50.frx":0000
      FormatStyle(2)  =   "frmEMSSA50.frx":015C
      FormatStyle(3)  =   "frmEMSSA50.frx":020C
      FormatStyle(4)  =   "frmEMSSA50.frx":02C0
      FormatStyle(5)  =   "frmEMSSA50.frx":0398
      FormatStyle(6)  =   "frmEMSSA50.frx":0450
      FormatStyle(7)  =   "frmEMSSA50.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSA50.frx":0550
   End
End
Attribute VB_Name = "frmEMSSA50"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const MODULE_NAME As String = "frmEMSSA50"
Private Const TITLE_NAME As String = "ค้นหาเอกสารการปรับยอดคงเหลือ"
Private Const SCREEN_ID As String = "EMSSA50"

Private Const MSK_DOC_DATE_FR As Integer = 0
Private Const MSK_DOC_DATE_TO As Integer = 1
Private Const MSK_ADJ_DATE_FR As Integer = 2
Private Const MSK_ADJ_DATE_TO As Integer = 3

Private Const CBO_DOC_STATUS_OPEN As Integer = 0
Private Const CBO_DOC_STATUS_APPROVE As Integer = 1
Private Const CBO_DOC_STATUS_ALL As Integer = 2

Private mOfficeMatAdjID As String
Private mAdjustOrgId As String
Private mSelected As Boolean

Private iMode As Enum_ScrMode

Dim mCOfficeMat As clsOfficeMat

Private Enum GCOL
   C_BUDGET_YEAR = 0
   C_DOC_NO
   C_DOC_DATE
   C_ADJUST_DATE
   C_ADJUST_TYPE_DESC
   C_STATUS_DESC
   C_PERIOD
   C_STATUS
   
   C_OFFICE_MAT_ADJUST_ID
   C_ORG_ID
   C_ADJUST_TYPE_R
   C_ADJUST_TYPE_P
   C_COUNT
End Enum

Private mBlnSearchOrg As Boolean

Public Property Get P_OFFICE_MAT_ADJUST_ID() As String
   P_OFFICE_MAT_ADJUST_ID = mOfficeMatAdjID
End Property

Public Property Get P_ADJUST_ORG_ID() As String
   P_ADJUST_ORG_ID = mAdjustOrgId
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

'----------------------------------------- f(x) -----------------------------------

Private Sub initGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปรับยอด", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปรับยอด", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignCenter)

   m_TotalWidth = 29

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

Dim j As Integer
   
   i = 0
   Call SetCtrlProperty(mskOrgCode, i)
   Call SetCtrlProperty(cmdOrg, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True, , gMaxLengthRemark250)
   Call SetSmartTextBoxProperty(txtDocNo, i, , , gMaxLengthDocNo)
   Call SetSmartTextBoxProperty(txtMatCode, i, , , gMaxLengthDocNo)
   Call SetCtrlProperty(cmdFindMatCode, i)
   
   For j = cmdDate.LBound To cmdDate.UBound
      Call SetCtrlProperty(mskDate(j), i)
      Call SetCtrlProperty(cmdDate(j), i)
   Next j
   
   Call SetCtrlProperty(optAdjustTypeR, i)
   Call SetCtrlProperty(optAdjustTypeP, i)
   Call SetCtrlProperty(optAdjustTypeA, i)
   Call SetCtrlProperty(cboDocStatus, i)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClearCon, i)
   
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdChoose, i)
   Call SetCtrlProperty(cmdClose, i)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   cboDocStatus.Clear
   cboDocStatus.AddItem CONST_TEXT_DOC_STATUS_ADJ_DRAFT
   cboDocStatus.AddItem CONST_TEXT_DOC_STATUS_ADJUSTED
   cboDocStatus.AddItem ALL_DESC
   cboDocStatus.listindex = CBO_DOC_STATUS_ALL
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdChoose.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdChoose.Enabled = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim i As Integer
Dim pData() As String
Dim cls As clsPipeData
Dim Rowcount As Integer

Dim sCondOrgId As String
Dim sDocNo As String
Dim sBudgetYear As String
Dim sOfficeMatCode As String
Dim sDocDateFr As String
Dim sDocDateTo As String
Dim sAdjDateFr As String
Dim sAdjDateTo As String
Dim sAdjType As String
Dim sDocStatus As String

   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   sServiceName = "E10_LstAdjust"
   
   sCondOrgId = mskOrgCode.tag
   sDocNo = txtDocNo.Text
   sBudgetYear = gUser.Default_Budget_Year
   sOfficeMatCode = txtMatCode.Text
   sDocDateFr = DateDMY2YMD(mskDate(MSK_DOC_DATE_FR).Text)
   sDocDateTo = DateDMY2YMD(mskDate(MSK_DOC_DATE_TO).Text)
   
   sAdjDateFr = DateDMY2YMD(mskDate(MSK_ADJ_DATE_FR).Text)
   sAdjDateTo = DateDMY2YMD(mskDate(MSK_ADJ_DATE_TO).Text)
   
   If optAdjustTypeR.value Then
      sAdjType = CONST_ADJUST_TYPE_R
   ElseIf optAdjustTypeP.value Then
      sAdjType = CONST_ADJUST_TYPE_P
   ElseIf optAdjustTypeA.value Then
      sAdjType = "A"
   Else
      sAdjType = ""
   End If
   sDocStatus = EncodeDocStatus(cboDocStatus.listindex)
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If Not sCondOrgId = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "COND_ORG_ID", sCondOrgId) Then GoTo BEFORE_EXIT
   End If
   
   If Not sDocNo = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   End If
   
   'If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   
   If Not sOfficeMatCode = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_CODE", sOfficeMatCode) Then GoTo BEFORE_EXIT
   End If
   
   If Not sDocDateFr = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "S_DOC_DATE", sDocDateFr) Then GoTo BEFORE_EXIT
   End If
   
   If Not sDocDateTo = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "E_DOC_DATE", sDocDateTo) Then GoTo BEFORE_EXIT
   End If
   
   If Not sAdjDateFr = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "S_ADJUST_DATE", sAdjDateFr) Then GoTo BEFORE_EXIT
   End If
   
   If Not sAdjDateTo = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "E_ADJUST_DATE", sAdjDateTo) Then GoTo BEFORE_EXIT
   End If
      
   If Not sAdjType = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "ADJUST_TYPE", sAdjType) Then GoTo BEFORE_EXIT
   End If
   
   If Not sDocStatus = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "STATUS", sDocStatus) Then GoTo BEFORE_EXIT
   End If
      
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   Rowcount = SASDGetValue(gSaSc, lngSout, ROW_COUNT)
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
   
      Call .init(gSaSc, ColumnPipe, Rowcount, GCOL.C_COUNT, lngSout)
      
      Call .SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL.C_DOC_NO, "DOC_NO")
      Call .SetValue(GCOL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(GCOL.C_ADJUST_DATE, "ADJUST_DATE")
      Call .SetValue(GCOL.C_PERIOD, "PERIOD")
      Call .SetValue(GCOL.C_STATUS, "STATUS")
      Call .SetValue(GCOL.C_OFFICE_MAT_ADJUST_ID, "OFFICE_MAT_ADJUST_ID")
      Call .SetValue(GCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(GCOL.C_ADJUST_TYPE_R, "ADJ_TYPE_R")
      Call .SetValue(GCOL.C_ADJUST_TYPE_P, "ADJ_TYPE_P")
      
      For i = 0 To Rowcount - 1
      
         pData(GCOL.C_BUDGET_YEAR) = .GetValue(GCOL.C_BUDGET_YEAR)
         pData(GCOL.C_DOC_NO) = .GetValue(GCOL.C_DOC_NO)
         pData(GCOL.C_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_DOC_DATE))
         pData(GCOL.C_ADJUST_DATE) = ThaiDate(.GetValue(GCOL.C_ADJUST_DATE))
         pData(GCOL.C_PERIOD) = .GetValue(GCOL.C_PERIOD)
         pData(GCOL.C_STATUS) = .GetValue(GCOL.C_STATUS)
         pData(GCOL.C_OFFICE_MAT_ADJUST_ID) = .GetValue(GCOL.C_OFFICE_MAT_ADJUST_ID)
         pData(GCOL.C_ORG_ID) = .GetValue(GCOL.C_ORG_ID)
         pData(GCOL.C_ADJUST_TYPE_R) = .GetValue(GCOL.C_ADJUST_TYPE_R)
         pData(GCOL.C_ADJUST_TYPE_P) = .GetValue(GCOL.C_ADJUST_TYPE_P)
         
         If (CInt(pData(GCOL.C_ADJUST_TYPE_R)) > 0) And (CInt(pData(GCOL.C_ADJUST_TYPE_P)) > 0) Then
            pData(GCOL.C_ADJUST_TYPE_DESC) = "ปรับยอด" & CONST_TEXT_ADJUST_TYPE_R & ", " & CONST_TEXT_ADJUST_TYPE_P
         ElseIf (CInt(pData(GCOL.C_ADJUST_TYPE_R)) > 0) Then
            pData(GCOL.C_ADJUST_TYPE_DESC) = "ปรับยอด" & CONST_TEXT_ADJUST_TYPE_R
         ElseIf (CInt(pData(GCOL.C_ADJUST_TYPE_P)) > 0) Then
            pData(GCOL.C_ADJUST_TYPE_DESC) = "ปรับยอด" & CONST_TEXT_ADJUST_TYPE_P
         Else
            pData(GCOL.C_ADJUST_TYPE_DESC) = ""
         End If
         pData(GCOL.C_STATUS_DESC) = DecodeDocStatus(pData(GCOL.C_STATUS))
         
         mCArray.Add pData
      Next i
   End With
   
   mCGridEx.Rebind

   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim WhichErr As Enum_ErrorType

ValidateData = False

   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrgCode.Visible = True And mskOrgCode.Enabled = True Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If txtDocNo.Text = "" And txtMatCode.Text = "" And _
      mskDate(MSK_DOC_DATE_FR).Text = gConstMskDate And _
      mskDate(MSK_DOC_DATE_TO).Text = gConstMskDate And _
      mskDate(MSK_ADJ_DATE_FR).Text = gConstMskDate And _
      mskDate(MSK_ADJ_DATE_TO).Text = gConstMskDate And _
      optAdjustTypeA.value And _
      cboDocStatus.listindex = CBO_DOC_STATUS_ALL Then
      
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.Visible = True And txtDocNo.Enabled = True Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(MSK_DOC_DATE_FR).Text, lblDocDateFr.Caption, False, True) Then
      mLock.UnlockUI
      If mskDate(MSK_DOC_DATE_FR).Visible And mskDate(MSK_DOC_DATE_FR).Enabled Then
         mskDate(MSK_DOC_DATE_FR).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(MSK_DOC_DATE_FR), mskDate(MSK_DOC_DATE_TO), _
                                     lblDocDateFr.Caption, lblAdjustDateTo.Caption, _
                                     False, False, False, WhichErr) Then
      Select Case WhichErr
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskDate(MSK_DOC_DATE_FR).Visible And mskDate(MSK_DOC_DATE_FR).Enabled Then
               mskDate(MSK_DOC_DATE_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskDate(MSK_DOC_DATE_TO).Visible And mskDate(MSK_DOC_DATE_TO).Enabled Then
               mskDate(MSK_DOC_DATE_TO).SetFocus
            End If
            GoTo BEFORE_EXIT
      End Select
   End If

   If Not AccValidate_Date(mskDate(MSK_ADJ_DATE_FR).Text, lblAdjustDateFr.Caption, False, True) Then
      mLock.UnlockUI
      If mskDate(MSK_ADJ_DATE_FR).Visible And mskDate(MSK_ADJ_DATE_FR).Enabled Then
         mskDate(MSK_ADJ_DATE_FR).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_FromTo_Ex(mskDate(MSK_ADJ_DATE_FR), mskDate(MSK_ADJ_DATE_TO), _
                                     lblDocDateFr.Caption, lblAdjustDateTo.Caption, _
                                     False, False, False, WhichErr) Then
      Select Case WhichErr
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskDate(MSK_ADJ_DATE_FR).Visible And mskDate(MSK_ADJ_DATE_FR).Enabled Then
               mskDate(MSK_ADJ_DATE_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskDate(MSK_ADJ_DATE_TO).Visible And mskDate(MSK_ADJ_DATE_TO).Enabled Then
               mskDate(MSK_ADJ_DATE_TO).SetFocus
            End If
            GoTo BEFORE_EXIT
      End Select
   End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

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

Private Sub GetGridData()
On Error GoTo ErrHandle

   mSelected = True
   mOfficeMatAdjID = mCArray(grdData.row, GCOL.C_OFFICE_MAT_ADJUST_ID)
   mAdjustOrgId = mCArray(grdData.row, GCOL.C_ORG_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetGridData")
   Err.Raise gErrhandler.LastErrNo, "GetGridData", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub cboDocStatus_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   Call GetGridData
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindMatCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOfficeMatClick(txtMatCode, , , mCOfficeMat, True) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindMatCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName) Then
      GoTo BEFORE_EXIT
   End If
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

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call GetGridData
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GrdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle
Dim i As Integer

   Call ClearGrid
   

   Call SetDefaultUserOrg(mskOrgCode, txtOrgName)

   txtDocNo.Text = ""
   txtMatCode.Text = ""
   
   For i = mskDate.LBound To mskDate.UBound
      mskDate(i).Text = gConstMskDate
   Next i
   
   optAdjustTypeA.value = True
   cboDocStatus.listindex = CBO_DOC_STATUS_ALL
   
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))
   If mskDate(Index).Visible And mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   iMode = Initial
   Call SetLocalMode(iMode)

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetLocalMode(iMode)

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

'----------------------------------- FORM EVENT ------------------------------------

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   mLock.init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)

   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   Call initGrid
   Call InitialData
   
   mBlnSearchOrg = CheckHavePermission(ADJ_OBJ_CODE, ADJ_SERVICE_CODE_SEARCH_ORG)
   Call SetDefaultUserOrg(mskOrgCode, txtOrgName)
   optAdjustTypeA.value = True

   Call CenterForm(Me)
   
   iMode = Initial
   Call SetLocalMode(iMode)

   mskOrgCode.Enabled = mBlnSearchOrg
   cmdOrg.Enabled = mBlnSearchOrg
   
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

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mLock = Nothing
   Set frmEMSSA50 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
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

   mskOrgCode.tag = ""
   txtOrgName.Text = ""
   
   Call ConditionChange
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskOrgCode)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cOrg As clsOrg
   Set cOrg = New clsOrg

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(cOrg, mskOrgCode) Then
      mLock.UnlockUI
      If mskOrgCode.Visible And mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName.Text = cOrg.Org_Name
   
   Set cOrg = Nothing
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

Private Sub optAdjustTypeA_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "optAdjustTypeA_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optAdjustTypeP_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "optAdjustTypeP_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optAdjustTypeR_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "optAdjustTypeR_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call ConditionChange

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatCode_Change()
On Error GoTo ErrHandle

   Call ConditionChange

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMatCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ConditionChange

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ConditionChange()
On Error GoTo ErrHandle
   Call ClearGrid
   iMode = Initial
   Call SetLocalMode(iMode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGridData")
   Err.Raise gErrhandler.LastErrNo, "ClearGridData", gErrhandler.LastErrMsg
End Sub

Private Function EncodeDocStatus(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_DOC_STATUS_OPEN
         EncodeDocStatus = CONST_DOC_STATUS_ADJ_DRAFT
      Case CBO_DOC_STATUS_APPROVE
         EncodeDocStatus = CONST_DOC_STATUS_ADJUSTED
      Case CBO_DOC_STATUS_ALL
         EncodeDocStatus = "A"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "EncodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case CONST_DOC_STATUS_ADJ_DRAFT
         DecodeDocStatus = CONST_TEXT_DOC_STATUS_ADJ_DRAFT
      Case CONST_DOC_STATUS_ADJUSTED
         DecodeDocStatus = CONST_TEXT_DOC_STATUS_ADJUSTED
      Case Else
         DecodeDocStatus = ""
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function
