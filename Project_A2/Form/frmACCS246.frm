VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS246 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   7455
   ClientLeft      =   60
   ClientTop       =   240
   ClientWidth     =   12300
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7455
   ScaleWidth      =   12300
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1410
      TabIndex        =   12
      Top             =   6480
      Width           =   6825
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   345
         Left            =   6330
         TabIndex        =   14
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   13
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   15
         Top             =   180
         Width           =   5025
         _extentx        =   8864
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS246.frx":0000
         textfont        =   "frmACCS246.frx":002C
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10335
      TabIndex        =   11
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   10
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1545
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   200
         Width           =   11475
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   3690
            Style           =   2  'Dropdown List
            TabIndex        =   20
            Top             =   300
            Width           =   1455
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1950
            TabIndex        =   18
            Top             =   300
            Width           =   645
            _extentx        =   1138
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS246.frx":0058
            textfont        =   "frmACCS246.frx":0084
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9915
            TabIndex        =   5
            Top             =   795
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9915
            TabIndex        =   4
            Top             =   360
            Width           =   1335
         End
         Begin VB.ComboBox cboRevenueType 
            Height          =   315
            Left            =   1950
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   1080
            Width           =   5620
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   2655
            TabIndex        =   2
            Top             =   690
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3030
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   690
            Width           =   4515
            _extentx        =   7964
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS246.frx":00B0
            textfont        =   "frmACCS246.frx":00DC
         End
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1950
            TabIndex        =   19
            Top             =   690
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   3150
            TabIndex        =   17
            Top             =   360
            Width           =   465
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1005
            TabIndex        =   16
            Top             =   360
            Width           =   870
         End
         Begin VB.Label lblRevenueType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายรับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   870
            TabIndex        =   8
            Top             =   1140
            Width           =   1020
         End
         Begin VB.Label lblOrg 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1185
            TabIndex        =   7
            Top             =   750
            Width           =   690
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4605
         Left            =   120
         TabIndex        =   9
         Top             =   1785
         Width           =   11475
         _ExtentX        =   20241
         _ExtentY        =   8123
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
         FormatStyle(1)  =   "frmACCS246.frx":0108
         FormatStyle(2)  =   "frmACCS246.frx":0264
         FormatStyle(3)  =   "frmACCS246.frx":0314
         FormatStyle(4)  =   "frmACCS246.frx":03C8
         FormatStyle(5)  =   "frmACCS246.frx":04A0
         FormatStyle(6)  =   "frmACCS246.frx":0558
         FormatStyle(7)  =   "frmACCS246.frx":0638
         ImageCount      =   0
         PrinterProperties=   "frmACCS246.frx":0658
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8250
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS246"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmACCS246"
Private Const SCREEN_ID As String = "ACCS246"
Private Const TITLE_NAME As String = "สืบค้นข้อมูลหนี้ค้างชำระและรายการชำระเกิน"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private mErrCode As Long
Private sORG_CENTER As String
Dim clsPrt As clsPrintGrid

Private Enum COL
   C_ORG_CODE
   C_ORG_NAME
   C_REVENUE_TYPE
   C_DOC_NO
   C_YY_MM_NAME
   C_INV_AMT
   C_D_AMT
   C_O_AMT
   C_STATUS
   C_ORDER_NO
   C_COUNT
End Enum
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
   sORG_CENTER = gUser.ORG_CENTER
   cboRevenueType.listindex = 0
   cboStatus.listindex = 2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If grdData.rowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   grdData.TabStop = False
   cmdPrint.Enabled = False
   chkToFile.value = vbUnchecked
   chkToFile.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtYear.Enabled = True
   txtYear.TabStop = True
   txtYear.alignment = vbCenter
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   txtYear.MaxValue = 0
   
   mskOrg.Enabled = True
   mskOrg.TabStop = True
   cmdOrg.TabStop = True
   
   txtOrgName.Enabled = False
   txtOrgName.TabStop = False
   txtOrgName.alignment = vbLeftJustify
   
   cboRevenueType.Enabled = True
   cboRevenueType.TabStop = True
   
   cboStatus.Enabled = True
   cboStatus.TabStop = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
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
   cboRevenueType.TabIndex = Index
   Index = Index + 1
   cboStatus.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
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
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   
   txtYear.Text = gUser.Default_Budget_Year
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   sORG_CENTER = gUser.ORG_CENTER
   
   cboRevenueType.Clear
   cboRevenueType.AddItem "ทั้งหมด"
   cboRevenueType.AddItem "ค่าเช่าเครื่องจักรกล"
   cboRevenueType.AddItem "ค่าขายทอดตลาด เครื่องจักร"
   cboRevenueType.AddItem "ค่าขายทอดตลาด พัสดุชำรุด"
   cboRevenueType.AddItem "ค่าขายทอดตลาด ครุภัณฑ์สำนักงาน"
   cboRevenueType.AddItem "ค่าขายทอดตลาด อาคาร / สำนักงาน"
   cboRevenueType.AddItem "ค่าขายทอดตลาด ครุภัณฑ์สำรวจ"
   cboRevenueType.AddItem "ค่าอุบัติเหตุ (ชดใช้ค่าเสียหาย)"
   cboRevenueType.listindex = 0
   
   cboStatus.Clear
   cboStatus.AddItem "ค้างชำระ"
   cboStatus.AddItem "ชำระเกิน"
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.listindex = 2
   
   cmdPrint.Enabled = False
   chkToFile.value = vbUnchecked
   chkToFile.Enabled = False
   txtToFile.Locked = True
   cmdToFile.Enabled = False
   grdData.TabStop = False
   
   SendKeys "{TAB}"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Set clsPrt = New clsPrintGrid

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงาน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการรับชำระ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสารอ้างอิงเลขที่", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประจำเดือน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่แจ้งหนี้", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ค้างชำระ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระเกิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ ", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORDER_NO", 3, jgexAlignCenter, , , False)

   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   clsPrt.ColumnFormat = "3|5|5|4|4|4|4|4|3"

   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   Dim fmtCon As JSFmtConditions
   Set fmtCon = grdData.FmtConditions
   With fmtCon
      With .Add(COL.C_ORDER_NO + 1, jgexEqual, "2").FormatStyle
         .BackColor = &HC0FFFF
         .FontBold = True
         .TextAlignment = jgexAlignRight
      End With
      With .Add(COL.C_ORDER_NO + 1, jgexEqual, "3").FormatStyle
         .BackColor = &HC0E0FF
         .FontBold = True
         .TextAlignment = jgexAlignRight
      End With
   End With

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   ValidateData = False
      
      If Not AccValidate_Lengh(txtYear.Text, lblYear.Caption, 4, 4, True) Then
         mLock.UnlockUI
         If txtYear.Visible And txtYear.Enabled Then
            txtYear.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Org_Ex(mskOrg, txtOrgName, lblOrg.Caption, False) Then
         mLock.UnlockUI
         If mskOrg.Visible And mskOrg.Enabled Then
            mskOrg.SetFocus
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
   Dim rowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sORG_ID As String
   Dim sREVENUE_TYPE As String
   Dim sSTATUS As String
   
   Dim clsSum As New clsSummation
   Dim strLastOrgCode As String
   
   LoadData = False
   
   sBUDGET_YEAR = txtYear.Text
   
   If mskOrg.Text <> gConstOrgFormat Then
      sORG_ID = mskOrg.tag
   End If
   
   sREVENUE_TYPE = cboRevenueType.listindex
      
   sSTATUS = ""
   Select Case cboStatus.listindex
      Case 0:   sSTATUS = "Y"
      Case 1:   sSTATUS = "O"
      Case 2:   sSTATUS = "A"
   End Select

   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE", sREVENUE_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   
   If sORG_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", sORG_CENTER) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A2_SrhRentCreditor", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_REVENUE_TYPE, "REVENUE_TYPE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_YY_MM_NAME, "YY_MM_NAME")
   Call cls.SetValue(COL.C_INV_AMT, "INV_AMT")
   Call cls.SetValue(COL.C_D_AMT, "D_AMT")
   Call cls.SetValue(COL.C_O_AMT, "O_AMT")
   Call cls.SetValue(COL.C_STATUS, "STATUS")

   Call clsSum.Init(COL.C_COUNT)
   For i = 0 To rowCount - 1
      pData(COL.C_ORG_CODE) = Format_Org(cls.GetValue(COL.C_ORG_CODE))
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_REVENUE_TYPE) = cls.GetValue(COL.C_REVENUE_TYPE)
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_YY_MM_NAME) = cls.GetValue(COL.C_YY_MM_NAME)
      pData(COL.C_INV_AMT) = Format_Money(cls.GetValue(COL.C_INV_AMT))
      pData(COL.C_D_AMT) = Format_Money(cls.GetValue(COL.C_D_AMT))
      pData(COL.C_O_AMT) = Format_Money(cls.GetValue(COL.C_O_AMT))
      pData(COL.C_STATUS) = cls.GetValue(COL.C_STATUS)
      
      If Not (strLastOrgCode = "" Or StrComp(pData(COL.C_ORG_CODE), strLastOrgCode) = 0) Then
         mCArray.Add clsSum.GetGroupSummationAndReset("|รวม||||{M}|{M}|{M}||2")
      End If
      
      Call clsSum.AddValues(pData())
      
      mCArray.Add pData
      
      strLastOrgCode = pData(COL.C_ORG_CODE)
   Next i
   
   mCArray.Add clsSum.GetGroupSummationAndReset("|รวม||||{M}|{M}|{M}||2")
   mCArray.Add clsSum.GetSumTotal("|รวมทั้งสิ้น||||{M}|{M}|{M}||3")

   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Set cls = Nothing
   Set clsSum = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Set cls = Nothing
   Set clsSum = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cboRevenueType_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRevenueType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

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
   Exit Sub
ErrHandle:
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


   Call ClearCondition
   Call ClearGrid
   
   mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsOrg
   Set cls = New clsOrg
   
   If Not OnCmdOrgClick(mskOrg, txtOrgName, cls) Then
      GoTo BEFORE_EXIT
   Else
      sORG_CENTER = cls.ORG_CENTER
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sCondition As String

   Load frmPreview

   Set clsPrt.VSPrinter = frmPreview.mSVSP
   Set clsPrt.initGrid = mCGridEx
   clsPrt.set_SCREEN_ID = SCREEN_ID
   clsPrt.set_TITLE_NAME = TITLE_NAME
   clsPrt.SET_ORIENTATION = orLandscape
   
   sCondition = "เงื่อนไข: ปีงบประมาณ " & txtYear.Text
   
   If mskOrg.Text <> gConstOrgFormat Then
      sCondition = sCondition & ", หน่วยงาน " & mskOrg.Text & " " & txtOrgName.Text
   End If
   
   If cboRevenueType.listindex <> 0 Then
      sCondition = sCondition & ", ประเภทรายรับ " & cboRevenueType.Text
   End If
   
   If cboStatus.listindex <> 2 Then
      sCondition = sCondition & ", สถานะ " & cboStatus.Text
   End If
   
   clsPrt.set_CONDITION = sCondition
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not clsPrt.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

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
   
   grdData.TabStop = True
   cmdPrint.Enabled = True
   chkToFile.Enabled = True
   
   mLock.UnlockUI
   If grdData.Visible And grdData.Enabled Then
      grdData.SetFocus
   End If
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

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

'==================================== Event ====================================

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

'==================================== Button ====================================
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmACCS246 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   
   mskOrg.tag = ""
   txtOrgName.Text = ""
   sORG_CENTER = ""
   Call ClearGrid
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim cls As clsOrg
   Set cls = New clsOrg

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOrg_Acc(cls, mskOrg) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name
   sORG_CENTER = cls.ORG_CENTER
   
BEFORE_EXIT:
   Set cls = Nothing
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
