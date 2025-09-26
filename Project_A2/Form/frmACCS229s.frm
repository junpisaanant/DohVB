VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS229s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการนำส่งเงิน"
   ClientHeight    =   6630
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9480
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6630
   ScaleWidth      =   9480
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1725
      Left            =   30
      TabIndex        =   2
      Top             =   0
      Width           =   9405
      Begin VB.CommandButton cmdDocType 
         Caption         =   "..."
         Height          =   320
         Left            =   7440
         TabIndex        =   22
         Top             =   570
         Width           =   375
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   4365
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   930
         Width           =   1515
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   345
         Left            =   8100
         TabIndex        =   6
         Top             =   180
         Width           =   1215
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   345
         Left            =   8100
         TabIndex        =   5
         Top             =   570
         Width           =   1215
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5550
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1290
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2850
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1290
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2520
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   210
         Width           =   4845
         _ExtentX        =   8546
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
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1725
         TabIndex        =   8
         Top             =   570
         Width           =   825
         _ExtentX        =   1455
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1725
         TabIndex        =   9
         Top             =   1290
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   4365
         TabIndex        =   10
         Top             =   1290
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRefDocNo 
         Height          =   315
         Left            =   1725
         TabIndex        =   11
         Top             =   930
         Width           =   2040
         _ExtentX        =   3598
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
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   1725
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   210
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox txtDocTypeName 
         Height          =   315
         Left            =   4365
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   570
         Width           =   3015
         _ExtentX        =   5318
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
      Begin VB.Label lblReiptType 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทรายรับที่นำส่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2835
         TabIndex        =   21
         Top             =   630
         Width           =   1485
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3855
         TabIndex        =   19
         Top             =   990
         Width           =   465
      End
      Begin VB.Label lblOrg 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   990
         TabIndex        =   16
         Top             =   270
         Width           =   690
      End
      Begin VB.Label lblBudgetYear 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   780
         TabIndex        =   15
         Top             =   630
         Width           =   900
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4140
         TabIndex        =   14
         Top             =   1343
         Width           =   180
      End
      Begin VB.Label lblRefDocDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ Pay in จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   570
         TabIndex        =   13
         Top             =   1343
         Width           =   1110
      End
      Begin VB.Label lblRefDocNo 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   795
         TabIndex        =   12
         Top             =   990
         Width           =   885
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8100
      TabIndex        =   1
      Top             =   6180
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   0
      Top             =   6180
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4365
      Left            =   30
      TabIndex        =   18
      Top             =   1770
      Width           =   9405
      _ExtentX        =   16589
      _ExtentY        =   7699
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
      FormatStyle(1)  =   "frmACCS229s.frx":0000
      FormatStyle(2)  =   "frmACCS229s.frx":015C
      FormatStyle(3)  =   "frmACCS229s.frx":020C
      FormatStyle(4)  =   "frmACCS229s.frx":02C0
      FormatStyle(5)  =   "frmACCS229s.frx":0398
      FormatStyle(6)  =   "frmACCS229s.frx":0450
      FormatStyle(7)  =   "frmACCS229s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS229s.frx":0550
   End
End
Attribute VB_Name = "frmACCS229s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmACCS229s"
Private Const SCREEN_ID As String = "ACCS229s"
Private Const TITLE_NAME As String = "ข้อมูลการนำส่งเงิน"
Private mLock As ClsLockUI

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCOrg As clsOrg
Private MainMode As Enum_ScrMode

Private mSelected As Boolean
Private mRefDocNo As String
Private mBudgetYear As String
Private mFlagFromTransPage As Boolean
Private Enum GCOL
   
   C_ORDER_NO = 0
   PAY_IN_DATE
   PAY_IN_NO
   SEND_TREASURY_NO
   REVENUE_TYPE_NAME
   SEND_TREASURY_AMT
   status

   
   C_COUNT
End Enum



Private mRevenueTypeId As String
Public Property Let P_REBENUETYPE_ID(sVal As String)
   mRevenueTypeId = sVal
End Property
Public Property Let P_FROM_TRANS_PAGE(sFlagFromTransPage As Boolean)
   mFlagFromTransPage = sFlagFromTransPage
End Property

Public Property Let P_BUDGET_YEAR(sBudgetYear As String)
   mBudgetYear = sBudgetYear
End Property
Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property
Public Property Get P_REF_DOC_NO() As String
   P_REF_DOC_NO = mRefDocNo
End Property

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)


   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบนำฝาก (Pay in)", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบนำฝาก (Pay in)", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารการนำส่ง", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทรายรับที่นำส่ง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่ง", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเอกสารการนำส่งเงิน", 4, jgexAlignCenter)
   
   m_TotalWidth = 16
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)


   grdData.Columns(1).Width = 735
   grdData.Columns(2).Width = 1155
   grdData.Columns(3).Width = 1845
   grdData.Columns(4).Width = 2010
   grdData.Columns(5).Width = 2475
   grdData.Columns(6).Width = 1410
   grdData.Columns(7).Width = 1740


   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim rowcount As Long
Dim cls As clsPipeData
Dim i As Integer
Dim pData() As String

Dim sBudgetYear As String
Dim sOrgID As String
Dim sRevenueTypeID As String
Dim sPayInDateFr As String
Dim sPayInDateTo As String
Dim sSendTreaseryNo As String
Dim status As String
LoadData = False

   mCArray.Clear
   sServiceName = "A2_LstSendTreasury"
   sBudgetYear = mBudgetYear
   sOrgID = gUser.ORG_ID
   sPayInDateFr = DateDMY2YMD(mskDate(0).Text)
   sPayInDateTo = DateDMY2YMD(mskDate(1).Text)
   sSendTreaseryNo = txtRefDocNo.Text
   
   Select Case cboStatus.listindex
      Case 0: status = ""
      Case 1: status = "Y"
      Case 2: status = "N"
   End Select
   
   
   pSASD = gSaSc.SASDAlloc
   


   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", status) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_DATE_FR", sPayInDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_DATE_TO", sPayInDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_NO", sSendTreaseryNo) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   
   With cls
      Call .Init(gSaSc, columnpipe, rowcount, GCOL.C_COUNT, rcode)
      
      Call .SetValue(GCOL.PAY_IN_DATE, "PAY_IN_DATE")
      Call .SetValue(GCOL.PAY_IN_NO, "PAY_IN_NO")
      Call .SetValue(GCOL.SEND_TREASURY_NO, "SEND_TREASURY_NO")
      Call .SetValue(GCOL.REVENUE_TYPE_NAME, "REVENUE_TYPE_NAME")
      Call .SetValue(GCOL.SEND_TREASURY_AMT, "SEND_TREASURY_AMT")
      Call .SetValue(GCOL.status, "STATUS")

      ReDim pData(GCOL.C_COUNT) As String
      
      For i = 0 To rowcount - 1
         pData(GCOL.C_ORDER_NO) = i + 1
         pData(GCOL.PAY_IN_DATE) = ThaiDate(.GetValue(GCOL.PAY_IN_DATE))
         pData(GCOL.PAY_IN_NO) = .GetValue(GCOL.PAY_IN_NO)
         pData(GCOL.SEND_TREASURY_NO) = .GetValue(GCOL.SEND_TREASURY_NO)
         pData(GCOL.REVENUE_TYPE_NAME) = .GetValue(GCOL.REVENUE_TYPE_NAME)
         pData(GCOL.SEND_TREASURY_AMT) = Format_Money(.GetValue(GCOL.SEND_TREASURY_AMT))
         pData(GCOL.status) = .GetValue(GCOL.status)
         If pData(GCOL.status) = "Y" Then
            pData(GCOL.status) = "ใช้งาน"
         Else
            pData(GCOL.status) = "ยกเลิก"
         End If
         mCArray.Add pData
      Next i
  
   End With
   

LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetDefaultControl()
On Error GoTo ErrHandle
   
   If mBudgetYear = "" Then mBudgetYear = gUser.Default_Budget_Year
   
   txtBudgetYear.Text = mBudgetYear
   txtOrgCode.Text = Format_OrgAddress(gUser.org_fullcode)
   txtOrgName.Text = gUser.org_name
   cboStatus.listindex = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultControl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultControl", gErrhandler.LastErrMsg
End Sub
Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   cboStatus.Clear
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "ใช้งาน"
   cboStatus.AddItem "ยกเลิก"
   
   


   Call SetSmartTextBoxProperty(txtOrgCode, TabIndex, True)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   Call SetSmartTextBoxProperty(txtBudgetYear, TabIndex, , eNumberOnly, 4)
   Call SetCtrlProperty(cmdDocType, TabIndex)

   Call SetSmartTextBoxProperty(txtRefDocNo, TabIndex, , , gMaxLengthDocNo)
   
   Call SetCtrlProperty(cboStatus, TabIndex)
   
   Call SetMskEdBoxProperty(mskDate(0), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDate(0), TabIndex)
   
   Call SetMskEdBoxProperty(mskDate(1), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDate(1), TabIndex)
   
   
   
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdClear, TabIndex)
   
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetCtrlProperty(cmdSelect, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)
   
   Call SetDefaultControl
   
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   txtRefDocNo.Text = ""
   
   txtOrgName.Text = Format_Org(gUser.org_fullcode)
   txtOrgName.Text = gUser.org_name
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   txtDocTypeName.Text = ""
   txtDocTypeName.tag = ""
   mRevenueTypeId = ""
   
   Call SetDefaultControl

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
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
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False
   Dim errType As Enum_ErrorType
   
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtDocTypeName.Text, "ประเภทรายรับที่นำส่ง", 1, 250, False) Then
      mLock.UnlockUI
      cmdDocType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not AccValidate_Lengh(txtRefDocNo.Text, "เลขที่เอกสาร", 1, 20) Then
      mLock.UnlockUI
      txtRefDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ใบนำฝาก (Pay in)", "ถึง", , , , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         mskDate(0).SetFocus
      Else
         mskDate(1).SetFocus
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

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case (ScrMode)
      Case Initial
         grdData.Enabled = False
         cmdSelect.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdSelect.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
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
   Call ClearGrid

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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(Index).Enabled Then mskDate(Index).SetFocus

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

Private Sub cmdDocType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   Dim frm As frmACCS224d
   Set frm = New frmACCS224d
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   frm.pServiceOption = "2"
   frm.pBudgetYear = txtBudgetYear.Text
   Load frm
   frm.Show vbModal
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   Call ClearGrid
   
   txtDocTypeName.Text = frm.pDocTypeName
   txtDocTypeName.tag = frm.pRevenueTypeId
   mRevenueTypeId = frm.pRevenueTypeId
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocType_Click")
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



Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MainMode = Initial
   Call SetLocalMode(MainMode)
   cmdSelect.Enabled = False
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   cmdSelect.Enabled = True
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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle
   mSelected = True
   mRefDocNo = mCArray(grdData.row, GCOL.SEND_TREASURY_NO)
   
   Call DoExit
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   MainMode = Initial
   Call SetLocalMode(MainMode)
   Call InitForm_Style(Me)
   Call InitCtrlProperty
   Call initGrid
   
   Me.Caption = TITLE_NAME & "[" & SCREEN_ID & "]"
   

   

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

   Set frmACCS220 = Nothing
   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   
   Set mCOrg = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   err.Raise gErrhandler.LastErrNo, "grdData_DblClick", gErrhandler.LastErrMsg
End Sub


Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid

   MainMode = Initial
   Call SetLocalMode(MainMode)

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

   Call ClearGrid
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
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

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   Call ClearGrid
   txtDocTypeName.Text = ""
   txtDocTypeName.tag = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
