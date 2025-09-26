VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS112 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7635
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11835
   LinkTopic       =   "Form1"
   ScaleHeight     =   7635
   ScaleWidth      =   11835
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   3180
      TabIndex        =   30
      Top             =   6740
      Width           =   2025
   End
   Begin VB.CommandButton cmdCancelConfirm 
      Caption         =   "ยกเลิกการโอนเงินเหลือจ่ายกลับส่วนกลาง"
      Height          =   375
      Left            =   0
      TabIndex        =   26
      Top             =   7140
      Width           =   3135
   End
   Begin VB.CommandButton cmdConfirmReturn 
      Caption         =   "ยืนยันการโอนเงินเหลือจ่ายกลับส่วนกลาง"
      Height          =   375
      Left            =   0
      TabIndex        =   5
      Top             =   6740
      Width           =   3135
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   4
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   2805
         Style           =   1  'Graphical
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   5850
         Width           =   375
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   6
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label Label49 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   60
            Width           =   435
         End
         Begin VB.Label Label48 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2820
            TabIndex        =   13
            Top             =   60
            Width           =   645
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8640
            TabIndex        =   12
            Top             =   60
            Width           =   885
         End
         Begin VB.Label Label38 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5700
            TabIndex        =   11
            Top             =   60
            Width           =   675
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4545
         Left            =   90
         TabIndex        =   1
         Top             =   1200
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   8017
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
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
         FormatStyle(1)  =   "frmACCS112.frx":0000
         FormatStyle(2)  =   "frmACCS112.frx":015C
         FormatStyle(3)  =   "frmACCS112.frx":020C
         FormatStyle(4)  =   "frmACCS112.frx":02C0
         FormatStyle(5)  =   "frmACCS112.frx":0398
         FormatStyle(6)  =   "frmACCS112.frx":0450
         FormatStyle(7)  =   "frmACCS112.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS112.frx":0550
      End
      Begin EMS.SmartTextBox txtTotalAmount 
         Height          =   315
         Left            =   9720
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   5850
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         Alignment       =   1
         NoChange        =   -1  'True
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Left            =   1620
         TabIndex        =   21
         Top             =   5850
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtGFMISNo 
         Height          =   315
         Left            =   5460
         TabIndex        =   24
         Top             =   5850
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   975
         Left            =   120
         TabIndex        =   15
         Top             =   120
         Width           =   11535
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   1830
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   615
            Width           =   375
         End
         Begin VB.CommandButton cmdClearCon 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10080
            TabIndex        =   23
            Top             =   550
            Width           =   1335
         End
         Begin VB.CommandButton cmdShowData 
            Caption         =   "แสดงข้อมูล"
            Height          =   375
            Left            =   10080
            TabIndex        =   17
            Top             =   120
            Width           =   1335
         End
         Begin VB.ComboBox cboBudgetYear 
            Height          =   315
            Left            =   1050
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   240
            Width           =   1215
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2280
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   615
            Width           =   4650
            _ExtentX        =   8202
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
            Left            =   1050
            TabIndex        =   29
            Top             =   615
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   225
            TabIndex        =   19
            Top             =   660
            Width           =   720
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   -150
            TabIndex        =   18
            Top             =   255
            Width           =   1095
         End
      End
      Begin VB.Label lblGFMISNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่อ้างอิงตามระบบ GFMIS"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3405
         TabIndex        =   25
         Top             =   5850
         Width           =   1965
      End
      Begin VB.Label lblReturnDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่บันทึกโอนเงิน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   225
         TabIndex        =   22
         Top             =   5850
         Width           =   1305
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9360
         TabIndex        =   3
         Top             =   5850
         Width           =   285
      End
   End
End
Attribute VB_Name = "frmACCS112"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS112"
Private Const SCREEN_ID = "ACCS112"
Private Const TITLE_NAME = "โอนเงินเหลือจ่ายกลับส่วนกลางสิ้นปีงบประมาณ"

Private Enum GCOL
   C_EXP_ID = 0
   
   C_EXP_NAME
   C_BRANCH_AMT
   C_TRANSFER_AMT
   C_RETURN_MY_AMT
   C_USED_AMT
   C_REMAIN_BUDGET
   
   C_COUNT
End Enum

Private mCOrg As clsOrg
Private mCAccJournal As clsAccJournal
Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private mReturnID As String
Private mStage As String

Private mJournalId As String

Private mHasReturnData As Boolean

Private MainMode As Enum_ScrMode

'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXP_ID", 1, jgexAlignLeft, , , False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เงินโอนขายบิล", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถัวจ่าย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "โอนกลับส่วนกลางระหว่างปี", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้ไป", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คงเหลือ", 3, jgexAlignRight)
   
   m_TotalWidth = 22
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(cboBudgetYear, i)
   Call SetCtrlProperty(mskOrgCode, i)
   Call SetCtrlProperty(cmdFind, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   
   Call SetCtrlProperty(cmdShowData, i)
   Call SetCtrlProperty(cmdClearCon, i)
   
   Call SetCtrlProperty(grdData, i)
   
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdCalen, i)
   
   Call SetSmartTextBoxProperty(txtGFMISNo, i, , eNumberOnly, 10, Align_Left)
   Call SetSmartTextBoxProperty(txtTotalAmount, i, True)
   
   Call SetCtrlProperty(cmdConfirmReturn, i)
   Call SetCtrlProperty(cmdCancelConfirm, i)
   
   Call SetCtrlProperty(cmdExit, i)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pData() As String
Dim sServiceName As String
Dim i As Long

Dim TotalReturnAmt As Double

Dim cls As clsPipeData
Set cls = New clsPipeData

   LoadData = False
   
   mCArray.Clear
   mCGridEX.Rebind
   
   sServiceName = "A1_LstRemainBudget"
   
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   txtOrgName.text = mCOrg.Org_Name
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   ReDim pData(GCOL.C_COUNT) As String
   
   Call cls.init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, rcode)
   Call cls.SetValue(GCOL.C_EXP_ID, "EXP_ID")
   
   Call cls.SetValue(GCOL.C_EXP_NAME, "EXPENSE_NAME")
   Call cls.SetValue(GCOL.C_BRANCH_AMT, "BRANCH_AMT")
   Call cls.SetValue(GCOL.C_TRANSFER_AMT, "TRANS_AMT")
   Call cls.SetValue(GCOL.C_RETURN_MY_AMT, "RETURN_BT_AMT")
   Call cls.SetValue(GCOL.C_REMAIN_BUDGET, "REMAIN_AMT")
   
   Call cls.SetValue(GCOL.C_USED_AMT, "USE_AMT")

   For i = 0 To RowCount - 1
      pData(GCOL.C_EXP_ID) = cls.GetValue(GCOL.C_EXP_ID)
      
      pData(GCOL.C_EXP_NAME) = cls.GetValue(GCOL.C_EXP_NAME)
      pData(GCOL.C_BRANCH_AMT) = Format_Money(cls.GetValue(GCOL.C_BRANCH_AMT))
      pData(GCOL.C_TRANSFER_AMT) = Format_Money(cls.GetValue(GCOL.C_TRANSFER_AMT))
      pData(GCOL.C_RETURN_MY_AMT) = Format_Money(cls.GetValue(GCOL.C_RETURN_MY_AMT))
      pData(GCOL.C_REMAIN_BUDGET) = Format_Money(cls.GetValue(GCOL.C_REMAIN_BUDGET))
      
      TotalReturnAmt = TotalReturnAmt + val(Unformat_Money(pData(GCOL.C_REMAIN_BUDGET)))
      
      pData(GCOL.C_USED_AMT) = Format_Money(cls.GetValue(GCOL.C_USED_AMT))
      
      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   txtTotalAmount.text = Format_Money(str$(TotalReturnAmt))
   
   mStage = ""
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function GetLastReturnBudget(Optional bShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pData() As String
Dim sServiceName As String
Dim cls As clsPipeData

Dim sBudgetYear As String
Dim sOrgCode As String
Dim sOrgName As String
Dim sTransferDate As String
Dim sTransferRefNo As String

Dim sTotalRemainAmt As Double

Dim i As Integer, j As Integer

Dim bEOF As Boolean
Dim intRecCount As Integer

Dim strSout As String
Dim sDtlOut As String

Dim lDtlOut As Long
Dim lngSout As Long

GetLastReturnBudget = False
   
   mCArray.Clear
   mCGridEX.Rebind
   
   mHasReturnData = False
   
   If cboBudgetYear.listindex = -1 Then
      If bShowMsg Then
         Call GetResMsg(0, GetMsg(Require_Data_Combo, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      mLock.UnlockUI
      If cboBudgetYear.Visible And cboBudgetYear.Enabled Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   sServiceName = "A1_GetReturnBudgetYear"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , bShowMsg) Then
      GoTo BEFORE_EXIT
   End If

   intRecCount = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   mHasReturnData = True
   MainMode = Ready

   For i = 0 To intRecCount - 1
      RowCount = SASDGetValue_Array(gSaSc, rcode, "ROW_COUNT", i)
      
      strSout = SASDGetValue_Array(gSaSc, rcode, "RECORD", i)
      lngSout = 1
      
      mReturnID = GetParam(strSout, lngSout, bEOF)
      sBudgetYear = GetParam(strSout, lngSout, bEOF)
      mStage = GetParam(strSout, lngSout, bEOF)
      
      sOrgCode = GetParam(strSout, lngSout, bEOF)
      sOrgName = GetParam(strSout, lngSout, bEOF)
      sTransferDate = GetParam(strSout, lngSout, bEOF)
      sTransferRefNo = GetParam(strSout, lngSout, bEOF)

      txtCreateUser.text = GetParam(strSout, lngSout, bEOF)
      txtUpdateUser.text = GetParam(strSout, lngSout, bEOF)
      
      txtCreateDate.text = ThaiDate(GetParam(strSout, lngSout, bEOF))
      txtUpdateDate.text = ThaiDate(GetParam(strSout, lngSout, bEOF))
      
      If sBudgetYear <> "" Then
         cboBudgetYear.text = sBudgetYear
      Else
         cboBudgetYear.listindex = -1
      End If
      
      mskOrgCode.text = sOrgCode
      txtOrgName.text = sOrgName
      
      mskDate.text = ThaiDate(sTransferDate)
      txtGFMISNo.text = sTransferRefNo
      
      ReDim pData(GCOL.C_COUNT) As String
      
      For j = 0 To RowCount - 1
         sDtlOut = SASDGetValue_Array(gSaSc, rcode, "RECORD" & "[" & i & "]", j)
         lDtlOut = 1
      
         pData(GCOL.C_EXP_NAME) = GetParam(sDtlOut, lDtlOut, bEOF)
         
         pData(GCOL.C_EXP_ID) = GetParam(sDtlOut, lDtlOut, bEOF)
         
         pData(GCOL.C_BRANCH_AMT) = Format_Money(GetParam(sDtlOut, lDtlOut, bEOF))
         pData(GCOL.C_TRANSFER_AMT) = Format_Money(GetParam(sDtlOut, lDtlOut, bEOF))
         pData(GCOL.C_RETURN_MY_AMT) = Format_Money(GetParam(sDtlOut, lDtlOut, bEOF))
         
         pData(GCOL.C_REMAIN_BUDGET) = Format_Money(GetParam(sDtlOut, lDtlOut, bEOF))
         
         sTotalRemainAmt = sTotalRemainAmt + val(Unformat_Money(pData(GCOL.C_REMAIN_BUDGET)))
         
         pData(GCOL.C_USED_AMT) = Format_Money(GetParam(sDtlOut, lDtlOut, bEOF))
   
         mCArray.Add pData
      Next j
   Next i
   
   txtTotalAmount.text = Format_Money(str(sTotalRemainAmt))
   
   mCGridEX.Rebind
   
   cmdConfirmReturn.Visible = False
   cmdCancelConfirm.Visible = False
   cmdCancelConfirm.Enabled = cBoolTag(cmdCancelConfirm.tag)

GetLastReturnBudget = True

BEFORE_EXIT:
   Call SetLocalMode(MainMode)
   
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetLastReturnBudget")
   Err.Raise gErrhandler.LastErrNo, "GetLastReturnBudget", gErrhandler.LastErrMsg
End Function

Private Function CancelConfirmReturn() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

CancelConfirmReturn = False

   sServiceName = "A1_UpdReturnBudgetStage"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RETURN_ID", mReturnID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_STAGE", "D") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_DATE", DateDMY2YMD(mskDate.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "END_OF_YEAR_FLAG", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not mCAccJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

CancelConfirmReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelConfirmReturn")
   Err.Raise gErrhandler.LastErrNo, "CancelConfirmReturn", gErrhandler.LastErrMsg
End Function

Private Function ConfirmReturnBudget() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

Dim RecordIndex As Integer

Dim sBudgetYear As String
Dim sEOYFlag As String
Dim sTransferDate As String
Dim sTransferRefNo As String
Dim sTotalAmt As String
Dim sRecordCount As String

Dim sExpId As String
Dim sExpAmt As String

ConfirmReturnBudget = False

   sServiceName = "A1_InsReturnBudget"
   
   sBudgetYear = cboBudgetYear.text
   sEOYFlag = CONST_END_OF_YEAR_FLAG
   sTransferDate = DateDMY2YMD(mskDate.text)
   sTransferRefNo = Trim$(txtGFMISNo.text)
   sTotalAmt = Unformat_Money(txtTotalAmount.text)
   sRecordCount = Trim$(str$(mCArray.ItemCount))
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "END_OF_YEAR_FLAG", sEOYFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_DATE", sTransferDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_REF_NO", sTransferRefNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", sTotalAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", sRecordCount) Then GoTo BEFORE_EXIT
   
   If Not mCAccJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   
   For RecordIndex = 1 To mCArray.ItemCount
      sExpId = mCArray(RecordIndex, GCOL.C_EXP_ID)
      sExpAmt = Unformat_Money(mCArray(RecordIndex, GCOL.C_REMAIN_BUDGET))
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_ID", sExpId, RecordIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_AMT", sExpAmt, RecordIndex - 1) Then GoTo BEFORE_EXIT
      
   Next RecordIndex
  
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT

ConfirmReturnBudget = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmReturnBudget")
   Err.Raise gErrhandler.LastErrNo, "ConfirmReturnBudget", gErrhandler.LastErrMsg
End Function

Private Function CancelReturnBudget() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

   sServiceName = "A1_UpdReturnBudgetStage"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelReturnBudget")
   Err.Raise gErrhandler.LastErrNo, "CancelReturnBudget", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

   If mCArray.ItemCount = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ข้อมูลค่าใช้จ่ายสำหรับโอนกลับส่วนกลาง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate.text, lblReturnDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskDate.Enabled And mskDate.Visible Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtGFMISNo.text, lblGFMISNo.Caption, 10, 10, True) Then
      mLock.UnlockUI
      If txtGFMISNo.Visible And txtGFMISNo.Enabled Then
         txtGFMISNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LookUpAccJournal(ByRef sJournalDesc As String, Optional bDelete As Boolean) As Boolean
On Error GoTo ErrHandle
Dim sOrgID As String
Dim sBudgetYear As String
Dim sTotalAmt As String
Dim sTransferDate As String
Dim sEfType As String

Set mCAccJournal = New clsAccJournal
LookUpAccJournal = False

   sBudgetYear = cboBudgetYear.text
   sOrgID = mCOrg.ORG_ID
   sTotalAmt = Unformat_Money(txtTotalAmount.text)
   sTransferDate = DateDMY2YMD(mskDate.text)
   sJournalDesc = "โอนเงินงบประมาณกลับส่วนกลางสิ้นปี " & _
                  mCOrg.ORG_FULLCODE & " " & mCOrg.Org_Name & _
                  " จำนวน " & Format_Money(sTotalAmt) & " บาท"
   sEfType = "EF18"
   
   Call mCAccJournal.Initialize
   Call mCAccJournal.AddHeader(sBudgetYear, sOrgID, sTransferDate, sJournalDesc, sEfType, mJournalId)
   
   Call mCAccJournal.AddJrDetail("D", sTotalAmt, "", "M160", "", "")
   Call mCAccJournal.AddJrDetail("C", sTotalAmt, "", "M295", "", "")
   
   If Not bDelete Then
      If Not mCAccJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   End If

LookUpAccJournal = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode, Optional ByVal chgEnableShowData As Boolean = True)
On Error GoTo ErrHandle

   cmdCancelConfirm.Left = cmdConfirmReturn.Left
   cmdCancelConfirm.Top = cmdConfirmReturn.Top

   If chgEnableShowData Then
      If mHasReturnData Then
         cmdShowData.Enabled = False
      Else
         cmdShowData.Enabled = cBoolTag(cmdShowData.tag)
      End If
   End If

   Select Case (ScrMode)
      Case Initial
         grdData.Enabled = False
         
         'Return Date
         lblReturnDate.Enabled = False
         mskDate.Enabled = False
         cmdCalen.Enabled = False
         
         'GFMIS No
         lblGFMISNo.Enabled = False
         txtGFMISNo.Enabled = False
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
         If (mCOrg.ORG_ID = gUser.ORG_ID) Or (mCOrg.ORG_ID <> gUser.ORG_ID And mCOrg.ORG_CENTER = "Y" And gUser.ORG_CENTER = "Y") Then
            cmdConfirmReturn.Visible = True: cmdConfirmReturn.Enabled = False
            cmdCancelConfirm.Visible = False: cmdCancelConfirm.Enabled = False
         Else
            cmdConfirmReturn.Visible = False
            cmdCancelConfirm.Visible = False
         End If
      Case Ready
         grdData.Enabled = True

               
         If (mCOrg.ORG_ID = gUser.ORG_ID) Or (mCOrg.ORG_ID <> gUser.ORG_ID And mCOrg.ORG_CENTER = "Y" And gUser.ORG_CENTER = "Y") Then
            If mStage = "" Or mStage = "D" Then
               'Return Date
               lblReturnDate.Enabled = True
               mskDate.Enabled = True
               cmdCalen.Enabled = True
               
               'GFMIS No
               lblGFMISNo.Enabled = True
               txtGFMISNo.Enabled = True
               
               
               cmdConfirmReturn.Visible = True: cmdConfirmReturn.Enabled = cBoolTag(cmdConfirmReturn.tag)
               cmdCancelConfirm.Visible = False: cmdCancelConfirm.Enabled = False
               
               cmdDetail.Visible = False
               cmdDetail.Enabled = False
            ElseIf mStage = "S" Then
               'Return Date
               lblReturnDate.Enabled = False
               mskDate.Enabled = False
               cmdCalen.Enabled = False
               
               'GFMIS No
               lblGFMISNo.Enabled = False
               txtGFMISNo.Enabled = False
               
               cmdConfirmReturn.Visible = False: cmdConfirmReturn.Enabled = False
               cmdCancelConfirm.Visible = True: cmdCancelConfirm.Enabled = cBoolTag(cmdCancelConfirm.tag)
               cmdDetail.Visible = True
               cmdDetail.Enabled = True
            ElseIf mStage = "R" Then
               cmdDetail.Visible = True
               cmdDetail.Enabled = True
            End If
         Else
            If mStage = "" Or mStage = "D" Then
               cmdDetail.Visible = False
               cmdDetail.Enabled = False
            ElseIf mStage = "S" Then
               cmdDetail.Visible = True
               cmdDetail.Enabled = True
            ElseIf mStage = "R" Then
               cmdDetail.Visible = True
               cmdDetail.Enabled = True
            End If
         End If

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub onCboBudgetYearClick(Optional bShowMsg As Boolean = True)
On Error GoTo ErrHandle

   Call ClearField(False)
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   
   If Not GetLastReturnBudget(bShowMsg) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "onCboBudgetYearClick")
   Err.Raise gErrhandler.LastErrNo, "onCboBudgetYearClick", gErrhandler.LastErrMsg
End Sub

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call onCboBudgetYearClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   Call ClickCalendar(mskDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Enabled Then mskDate.SetFocus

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

Private Sub ClearField(Optional bClearOrg As Boolean = True)
On Error GoTo ErrHandle

   If gUser.ORG_CENTER = "Y" And bClearOrg Then
      mskOrgCode.text = gConstOrgFormat
      txtOrgName.text = ""
   End If

   mskDate.text = gConstMskDate
   txtGFMISNo.text = ""
   
   txtCreateUser.text = ""
   txtCreateDate.text = ""
   
   txtUpdateUser.text = ""
   txtUpdateDate.text = ""
   
   txtTotalAmount.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub OnClearConditionClick()
On Error GoTo ErrHandle

'''   If cboBudgetYear.ListCount > 0 Then
'''      cboBudgetYear.listindex = 0
'''   Else
'''      cboBudgetYear.listindex = -1
'''   End If
   
   If gUser.ORG_CENTER = "Y" Then
      cboBudgetYear.Clear
   End If
   
   Call ClearField
   
   MainMode = Initial
   Call SetLocalMode(MainMode, False)
   
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnClearConditionClick")
   Err.Raise gErrhandler.LastErrNo, "OnClearConditionClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle

   Call OnClearConditionClick

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm2 = New frmJournalTracking
  If Not frm2.SelectCancel Then
      
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A102"
         frm2.P_DOC_ID = mReturnID
         frm2.P_SERVICE_OPTION = "T"
         frm2.P_APP_CODE = "A1"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
   End If
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg) Then GoTo BEFORE_EXIT
   
   Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID, False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdShowData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mReturnID = ""
   If cboBudgetYear.listindex = -1 Then
      MsgBox GetMsg(Reguire_OptionButton, Label2.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboBudgetYear.Enabled And cboBudgetYear.Visible Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdShowData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cboBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call onCboBudgetYearClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                       FORM EVENT ZONE                          #
'#                                                                #
'##################################################################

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
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCAccJournal = New clsAccJournal
   Set mCOrg = New clsOrg
   
   Me.tag = SCREEN_ID
   cmdConfirmReturn.tag = "CONFIRM"
   cmdCancelConfirm.tag = "CANCEL_CONFIRM"
   cmdShowData.tag = "SHOW_DATA"
   
   Call LoadP2PicCalen(cmdCalen)
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty
   
   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   txtOrgName.text = mCOrg.Org_Name
   
   Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID, False)
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   If gUser.ORG_CENTER = "Y" Then
      mskOrgCode.Enabled = True
      cmdFind.Enabled = True
   Else
      mskOrgCode.Enabled = False
      cmdFind.Enabled = False
      If Not GetLastReturnBudget(False) Then GoTo BEFORE_EXIT
   End If
   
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
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set mCOrg = Nothing
   Set frmACCS112 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

'############################################################################

Private Sub SetTransferMode(pFromConfirmButton As Boolean)
On Error GoTo ErrHandle

   If pFromConfirmButton Then
      cmdConfirmReturn.Visible = False
      cmdConfirmReturn.Enabled = False
      
      cmdCancelConfirm.Visible = True
      cmdCancelConfirm.Enabled = cBoolTag(cmdCancelConfirm.tag)
   Else
      cmdConfirmReturn.Visible = True
      cmdConfirmReturn.Enabled = cBoolTag(cmdConfirmReturn.tag)
      
      cmdCancelConfirm.Visible = False
      cmdCancelConfirm.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTransferMode")
   Err.Raise gErrhandler.LastErrNo, "SetTransferMode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdConfirmReturn_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sJournalDesc As String

   MainMode = Initial
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LookUpAccJournal(sJournalDesc) Then GoTo BEFORE_EXIT
   If Not ConfirmReturnBudget Then GoTo BEFORE_EXIT
   
   If Not GetLastReturnBudget Then GoTo BEFORE_EXIT
   
   Call SetTransferMode(True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirmReturn_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sJournalDesc As String

   If MsgBox("ต้องการ" & cmdCancelConfirm.Caption & "ใช่หรือไม่" _
                  , vbYesNo + vbQuestion + vbDefaultButton2 _
                  , MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LookUpAccJournal(sJournalDesc, True) Then GoTo BEFORE_EXIT
   If Not CancelConfirmReturn Then GoTo BEFORE_EXIT
   mHasReturnData = False
   
   Call OnClearConditionClick
'   Call ClearField
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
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

   Set mCOrg = New clsOrg
   txtOrgName.text = ""

   Call ClearGrid
   cboBudgetYear.Clear
   
   mHasReturnData = False
   
   MainMode = Initial
   Call SetLocalMode(MainMode)
   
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

   Call SetHighLightMaskEdBox(mskOrgCode)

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

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   txtOrgName.text = mCOrg.Org_Name
   
   Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID, False)
   
   If Not GetLastReturnBudget(False) Then GoTo BEFORE_EXIT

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

