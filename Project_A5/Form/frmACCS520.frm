VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS520 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11745
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7230
   ScaleWidth      =   11745
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1560
      TabIndex        =   10
      Top             =   6480
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   12
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5460
         TabIndex        =   11
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtTofile 
         Height          =   315
         Left            =   1230
         TabIndex        =   18
         Top             =   180
         Width           =   4185
         _ExtentX        =   7382
         _ExtentY        =   556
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
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   8
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1245
         Left            =   150
         TabIndex        =   1
         Top             =   210
         Width           =   11355
         Begin VB.CheckBox chkCloseBgFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวมยอดปิดบัญชีสิ้นปี"
            Height          =   315
            Left            =   7485
            TabIndex        =   21
            Top             =   720
            Width           =   1800
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   1
            Left            =   5400
            Style           =   2  'Dropdown List
            TabIndex        =   20
            Top             =   360
            Width           =   1800
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1440
            TabIndex        =   16
            Top             =   360
            Width           =   705
            _ExtentX        =   1244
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
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Left            =   2190
            TabIndex        =   14
            Top             =   720
            Width           =   375
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   0
            Left            =   3120
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   360
            Width           =   1800
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9720
            TabIndex        =   3
            Top             =   300
            Width           =   1335
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9720
            TabIndex        =   2
            Top             =   720
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2610
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   720
            Width           =   4575
            _ExtentX        =   8070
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
         Begin MSMask.MaskEdBox MskOrgCode 
            Height          =   315
            Left            =   1440
            TabIndex        =   17
            Top             =   720
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   5055
            TabIndex        =   19
            Top             =   420
            Width           =   180
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   495
            TabIndex        =   6
            Top             =   450
            Width           =   870
         End
         Begin VB.Label lblDepartment 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   675
            TabIndex        =   5
            Top             =   780
            Width           =   690
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งวดที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2640
            TabIndex        =   4
            Top             =   420
            Width           =   375
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4875
         Left            =   150
         TabIndex        =   7
         Top             =   1500
         Width           =   11355
         _ExtentX        =   20029
         _ExtentY        =   8599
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
         FormatStyle(1)  =   "frmACCS520.frx":0000
         FormatStyle(2)  =   "frmACCS520.frx":015C
         FormatStyle(3)  =   "frmACCS520.frx":020C
         FormatStyle(4)  =   "frmACCS520.frx":02C0
         FormatStyle(5)  =   "frmACCS520.frx":0398
         FormatStyle(6)  =   "frmACCS520.frx":0450
         FormatStyle(7)  =   "frmACCS520.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS520.frx":0550
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7965
      Top             =   6555
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS520"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS520"
Private Const SCREEN_ID = "ACCS520"
Private Const TITLE_NAME = "สืบค้นข้อมูลยอดคงเหลือบัญชีแยกประเภททั่วไป (EF20)"

Private mLock As clsLockUI
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private iMode As Enum_ScrMode
Private mErrCode As Long

Private mORG_ID As String

Private Enum COL
   C_ACC_CODE = 0
   C_ACC_NAME
   C_DR_MM_AMT
   C_CR_MM_AMT
   C_CF_DR_MM_AMT
   C_CF_CR_MM_AMT
   C_SEQ_NO
   C_COUNT
End Enum


Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

Dim obj As control

   txtYear.Text = gUser.Default_Budget_Year
   txtToFile.Text = ""
   chkToFile.value = 0
   cboMonth(0).listindex = 0
   cboMonth(1).listindex = -1
   
   MskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   mORG_ID = gUser.ORG_ID
   txtOrgName.Text = gUser.ORG_NAME
   chkCloseBgFlag.value = 0
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim cls As clsOrg
   Set cls = New clsOrg
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'    If cboMonth(0).Text <> "" And cboMonth(1).Text = "" Then
'       cboMonth(1).listindex = cboMonth(0).listindex + 1
'    End If
    
    If cboMonth(0).listindex < 0 Then
       MsgBox GetMsg(Missing_Data, "งวดที่"), vbExclamation, MSG_TITLE_EXCLAMATION
       mLock.UnlockUI
       If cboMonth(0).Visible And cboMonth(0).Enabled Then
          cboMonth(0).SetFocus
       End If
       GoTo BEFORE_EXIT
    End If
    
    cboMonth(1).listindex = cboMonth(0).listindex + 1
    
    If Not cboMonth(0).listindex <= (cboMonth(1).listindex - 1) Then
       MsgBox GetMsg(Invalid_Higher, "งวดที่", "งวดที่ (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
       mLock.UnlockUI
       If cboMonth(0).Visible And cboMonth(0).Enabled Then
          cboMonth(0).SetFocus
       End If
       GoTo BEFORE_EXIT
    End If
    
'    If cboMonth(1).listindex = 0 Or cboMonth(1).listindex = -1 Then
'       cboMonth(1).listindex = cboMonth(0).listindex + 1 ' +FreeItem
'    End If
      
   If txtOrgName.Text = "" Then
      If Not GetOrg_Acc(cls, MskOrgCode) Then
         If MskOrgCode.Visible And MskOrgCode.Enabled Then MskOrgCode.SetFocus
         GoTo BEFORE_EXIT
      Else
         MskOrgCode.Text = cls.ORG_FULLCODE
         txtOrgName.Text = cls.ORG_NAME
         mORG_ID = cls.ORG_ID
      End If
   End If

   If Not Validate_MskOrgAddress(MskOrgCode, True, "หน่วยงาน") Then
      mLock.UnlockUI
      If MskOrgCode.Visible And MskOrgCode.Enabled Then MskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetTabIndex()
On Error GoTo ErrHandle

Dim Index As Integer

   Index = 0
   txtYear.tabIndex = Index
   Index = Index + 1
   cboMonth(0).tabIndex = Index
   Index = Index + 1
   cboMonth(1).tabIndex = Index
   Index = Index + 1
   MskOrgCode.tabIndex = Index
   Index = Index + 1
   cmdOrg.tabIndex = Index
   Index = Index + 1
   chkCloseBgFlag.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   chkToFile.tabIndex = Index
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

Private Sub setModePrint(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case mode
      Case initial
         chkToFile.value = vbUnchecked
         chkToFile.Enabled = False
         txtToFile.Text = ""
         txtToFile.Locked = True
         cmdToFile.Enabled = False
         cmdPrint.Enabled = False
         
      Case Ready
         chkToFile.Enabled = True
         cmdPrint.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setModePrint")
   Err.Raise gErrhandler.LastErrNo, "setModePrint", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
Dim fmtCon As JSFmtCondition

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดบิต (งวดนี้)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครดิต (งวดนี้)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดบิด (สะสม)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครดิต (สะสม)", 3, jgexAlignRight)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   
   Call mCArray.Init(COL.C_COUNT)
      
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   Set fmtCon = grdData.FmtConditions.Add(COL.C_ACC_NAME + 1, jgexEqual, "รวม")
      
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.FontBold = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode  As Long
   Dim sData As String
   Dim RowCount  As Long
   Dim pData(0 To COL.C_COUNT) As String
   Dim i  As Long
   Dim strprint  As String
   Dim pcol() As Long
   Dim cls As clsPipeData
   Dim DrMmAmt  As String
   Dim CrMmAmt  As String
   Dim CfDrAmt  As String
   Dim CfCrAmt  As String
   Dim sPeriodFr As String
   Dim sPeriodTo As String
   Dim sCloseBg As String
   Dim totDrMmAmt As Double
   Dim totCrMmAmt As Double
   Dim totCfDrAmt As Double
   Dim totCfCrAmt As Double

   totDrMmAmt = 0
   totCrMmAmt = 0
   totCfDrAmt = 0
   totCfCrAmt = 0

   LoadData = False
   
   mCArray.Clear
   
   
   Call GetIndexOfCboMonth(cboMonth(0), sPeriodFr)
   Call GetIndexOfCboMonth(cboMonth(1), sPeriodTo)
   
    If chkCloseBgFlag.value = 1 Then
           sCloseBg = "Y"
   Else
           sCloseBg = "N"
   End If
         
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEQ_NO_FR", sPeriodFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEQ_NO_TO", sPeriodTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_BG_FLAG", sCloseBg) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_RepACCR513", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_DR_MM_AMT, "DR_MM_AMT")
   Call cls.SetValue(COL.C_CR_MM_AMT, "CR_MM_AMT")
   Call cls.SetValue(COL.C_CF_DR_MM_AMT, "CF_DR_MM_AMT")
   Call cls.SetValue(COL.C_CF_CR_MM_AMT, "CF_CR_MM_AMT")
   Call cls.SetValue(COL.C_SEQ_NO, "SEQ_NO")
 
   Call mCArray.Init(COL.C_COUNT)
   For i = 0 To RowCount - 1
      DrMmAmt = Format_Money(cls.GetValue(COL.C_DR_MM_AMT))
      CrMmAmt = Format_Money(cls.GetValue(COL.C_CR_MM_AMT))
      CfDrAmt = Format_Money(cls.GetValue(COL.C_CF_DR_MM_AMT))
      CfCrAmt = Format_Money(cls.GetValue(COL.C_CF_CR_MM_AMT))
      
      totDrMmAmt = CDbl(Unformat_Money(DrMmAmt)) + totDrMmAmt
      totCrMmAmt = CDbl(Unformat_Money(CrMmAmt)) + totCrMmAmt
      totCfDrAmt = CDbl(Unformat_Money(CfDrAmt)) + totCfDrAmt
      totCfCrAmt = CDbl(Unformat_Money(CfCrAmt)) + totCfCrAmt
         
      pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
      pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
      pData(COL.C_DR_MM_AMT) = DrMmAmt
      pData(COL.C_CR_MM_AMT) = CrMmAmt
      pData(COL.C_CF_DR_MM_AMT) = CfDrAmt
      pData(COL.C_CF_CR_MM_AMT) = CfCrAmt
      pData(COL.C_SEQ_NO) = cls.GetValue(COL.C_SEQ_NO)

      mCArray.Add pData
      
      If i = RowCount - 1 Then
            pData(COL.C_ACC_CODE) = ""
            pData(COL.C_ACC_NAME) = "รวม"
            pData(COL.C_DR_MM_AMT) = Format_Money(str(totDrMmAmt))
            pData(COL.C_CR_MM_AMT) = Format_Money(str(totCrMmAmt))
            pData(COL.C_CF_DR_MM_AMT) = Format_Money(str(totCfDrAmt))
            pData(COL.C_CF_CR_MM_AMT) = Format_Money(str(totCfCrAmt))
            pData(COL.C_SEQ_NO) = ""
            mCArray.Add pData
      End If
      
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

Private Sub cboMonth_Click(Index As Integer)
On Error GoTo ErrHandle

   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = initial
   End If
      
   Call setModePrint(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkCloseBgFlag_Click()
On Error GoTo ErrHandle

 If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = initial
   End If
   
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkCloseBgFlag_Click")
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
   Err.Raise gErrhandler.LastErrNo, "chkToFile_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If MskOrgCode.Visible And MskOrgCode.Enabled Then
      MskOrgCode.SetFocus
   ElseIf txtYear.Visible And txtYear.Enabled Then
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Dim cls As clsOrg
   Set cls = New clsOrg
   Call OnCmdOrgClick(MskOrgCode, txtOrgName, cls)
   mORG_ID = cls.ORG_ID
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Dim sCondition As String
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   
   cls.ColumnFormat = "2|4|3|3|3|3"
     
   If cboMonth(1).Text <> "" Then
      sCondition = "เงื่อนไข: หน่วยงาน " & MskOrgCode.Text & " " & txtOrgName.Text & ", ปีงบประมาณ " & txtYear.Text & ", เดือน " & cboMonth(0).Text & " - " & cboMonth(1).Text
   Else
      sCondition = "เงื่อนไข: หน่วยงาน " & MskOrgCode.Text & " " & txtOrgName.Text & ", ปีงบประมาณ " & txtYear.Text & ", เดือน " & cboMonth(0).Text
   End If
   
   cls.set_CONDITION = sCondition
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
  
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

   If Not ValidateData Then GoTo BEFORE_EXIT
   If LoadData Then
      grdData.TabStop = True
      iMode = Ready
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
   Else
      grdData.TabStop = False
      iMode = initial
      mLock.UnlockUI
      If MskOrgCode.Visible And MskOrgCode.Enabled Then
         MskOrgCode.SetFocus
      ElseIf txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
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
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iMode = initial
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call SetTabIndex
   Call initGrid
   Call LoadComboBudgetMonth(cboMonth(0), True, False)
   Call LoadComboBudgetMonth(cboMonth(1), True, True)
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgCode.Enabled = True
      cmdOrg.Enabled = True
   Else
      MskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   End If
   Call ClearField
   MskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mORG_ID = gUser.ORG_ID
   txtYear.Text = gUser.Default_Budget_Year
   
   If MskOrgCode.Visible And MskOrgCode.Enabled Then
      MskOrgCode.SetFocus
   ElseIf txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   
   Label1.Visible = False
   cboMonth(1).Visible = False
  
   Call setModePrint(iMode)
      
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

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   txtOrgName.Text = ""
   mORG_ID = ""
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = initial
   End If
   
   Call setModePrint(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskOrgCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   
   Dim cls As clsOrg
   Set cls = New clsOrg

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, MskOrgCode) Then GoTo BEFORE_EXIT

   MskOrgCode.Text = cls.ORG_FULLCODE
   txtOrgName.Text = cls.ORG_NAME
   mORG_ID = cls.ORG_ID


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = initial
   End If
   
   Call setModePrint(iMode)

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
