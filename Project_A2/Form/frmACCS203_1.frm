VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS203_1 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "รายละเอียดการชำระ [ACCS203_1]"
   ClientHeight    =   5820
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11010
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5820
   ScaleWidth      =   11010
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "cbomonth(0).ListIndex=0"
      Height          =   5820
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10995
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1300
         Left            =   120
         TabIndex        =   9
         Top             =   90
         Width           =   10785
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9360
            TabIndex        =   21
            Top             =   780
            Width           =   1215
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9360
            TabIndex        =   20
            Top             =   300
            Width           =   1215
         End
         Begin EMS.SmartTextBox txtYearTo 
            Height          =   315
            Left            =   7800
            TabIndex        =   19
            Top             =   750
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   1
            Left            =   5780
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   750
            Width           =   1815
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1500
            TabIndex        =   13
            Top             =   360
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   0
            Left            =   1500
            Style           =   2  'Dropdown List
            TabIndex        =   11
            Top             =   750
            Width           =   1815
         End
         Begin EMS.SmartTextBox txtYearFrom 
            Height          =   315
            Left            =   3600
            TabIndex        =   15
            Top             =   750
            Width           =   705
            _ExtentX        =   1244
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
         Begin VB.Label Label8 
            BackColor       =   &H00FFFFFF&
            Caption         =   "/"
            Height          =   195
            Left            =   7605
            TabIndex        =   18
            Top             =   810
            Width           =   135
         End
         Begin VB.Label Label7 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงเดือน / ปี"
            Height          =   195
            Left            =   4800
            TabIndex        =   16
            Top             =   810
            Width           =   975
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            Caption         =   "/"
            Height          =   195
            Left            =   3360
            TabIndex        =   14
            Top             =   810
            Width           =   135
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            Height          =   255
            Left            =   510
            TabIndex        =   12
            Top             =   390
            Width           =   855
         End
         Begin VB.Label lblDivision 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เดือน / ปีที่ชำระ"
            Height          =   195
            Left            =   255
            TabIndex        =   10
            Top             =   810
            Width           =   1110
         End
      End
      Begin EMS.SmartTextBox txtQty 
         Height          =   315
         Left            =   6630
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   5130
         Width           =   645
         _ExtentX        =   1138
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
      Begin EMS.SmartTextBox txtBalance 
         Height          =   315
         Left            =   6630
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   4755
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16711680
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
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtAmt 
         Height          =   315
         Left            =   6630
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   4395
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   556
         Alignment       =   1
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
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   9690
         TabIndex        =   1
         Top             =   5355
         Width           =   1215
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2865
         Left            =   120
         TabIndex        =   2
         Top             =   1440
         Width           =   10785
         _ExtentX        =   19024
         _ExtentY        =   5054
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
         FormatStyle(1)  =   "frmACCS203_1.frx":0000
         FormatStyle(2)  =   "frmACCS203_1.frx":015C
         FormatStyle(3)  =   "frmACCS203_1.frx":020C
         FormatStyle(4)  =   "frmACCS203_1.frx":02C0
         FormatStyle(5)  =   "frmACCS203_1.frx":0398
         FormatStyle(6)  =   "frmACCS203_1.frx":0450
         FormatStyle(7)  =   "frmACCS203_1.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS203_1.frx":0550
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   195
         Left            =   8370
         TabIndex        =   23
         Top             =   4815
         Width           =   285
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   195
         Left            =   8370
         TabIndex        =   22
         Top             =   4470
         Width           =   285
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "คงเหลือ (งวด)"
         Height          =   195
         Left            =   5595
         TabIndex        =   5
         Top             =   5190
         Width           =   945
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "คงเหลือ"
         Height          =   195
         Left            =   6000
         TabIndex        =   4
         Top             =   4815
         Width           =   540
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมชำระแล้วทั้งสิ้น"
         Height          =   195
         Left            =   5235
         TabIndex        =   3
         Top             =   4455
         Width           =   1320
      End
   End
End
Attribute VB_Name = "frmACCS203_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS203_1"
Private Const SCREEN_ID = "ACCS203_1"
Private Const TITLE_NAME = "รายละเอียดการชำระ"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private bFormLoad As Boolean

Private m_DEBTOR_ID As String

Private Enum COL
   C_REC_COUNT
   C_PAY_SEQ_NO
   C_MONTH_YEAR
   C_RCP_DATE
   C_RCP_NO
   C_PAY_AMT
   C_GF13_NO
   C_GF16_NO
   C_PAY_MONTH
   C_PAY_YEAR
   C_COUNT
End Enum

Public Property Let P_DEBTOR_ID(pData As String)
   m_DEBTOR_ID = pData
End Property
'=============================== Sub Program ===============================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub DefaultYear()
On Error GoTo ErrHandle

   If Len(txtYear.Text) = 4 Then
      Select Case cboMonth(0).listindex
         Case 1, 2, 3 'October - December
            txtYearFrom.Text = val(txtYear.Text) - 1
         Case 4, 5, 6, 7, 8, 9, 10, 11, 12 'January - September
            txtYearFrom.Text = txtYear.Text
         Case Else
            txtYearFrom.Text = ""
      End Select
      
      Select Case cboMonth(1).listindex
         Case 1, 2, 3 'October - December
            txtYearTo.Text = val(txtYear.Text) - 1
         Case 4, 5, 6, 7, 8, 9, 10, 11, 12 'January - September
            txtYearTo.Text = txtYear.Text
         Case Else
            txtYearTo.Text = ""
      End Select
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultYear")
   err.Raise gErrhandler.LastErrNo, "DefaultYear", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle

   txtYear.Text = ""
   cboMonth(0).listindex = 0
   txtYearFrom.Text = ""
   cboMonth(1).listindex = 0
   txtYearTo.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearCondition")
   err.Raise gErrhandler.LastErrNo, "clearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub clearDetail()
On Error GoTo ErrHandle

   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   txtAmt.Text = ""
   txtBalance.Text = ""
   txtQty.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearDetail")
   err.Raise gErrhandler.LastErrNo, "clearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYear.TabIndex = Index
   Index = Index + 1
   cboMonth(0).TabIndex = Index
   Index = Index + 1
   txtYearFrom.TabIndex = Index
   Index = Index + 1
   cboMonth(1).TabIndex = Index
   Index = Index + 1
   txtYearTo.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabindex")
   err.Raise gErrhandler.LastErrNo, "SetTabindex", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   Dim eERR As Enum_ErrorType
   
   If Not AccValidate_BudgetYear(txtYear.Text, , False) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If cboMonth(0).listindex > 0 And txtYearFrom.Text = "" Then
      MsgBox GetMsg(Missing_Data, "ปีที่ชำระจาก"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtYearFrom.Visible And txtYearFrom.Enabled Then
         txtYearFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboMonth(0).listindex < 1 And txtYearFrom.Text <> "" Then
      MsgBox GetMsg(Missing_Data, "เดือนที่ชำระจาก"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboMonth(0).Visible And cboMonth(0).Enabled Then
         cboMonth(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If txtYearFrom.Text <> "" And Len(txtYearFrom.Text) <> 4 Then
      MsgBox GetMsg(Invalid_Data, "ปีที่ชำระจาก"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtYearFrom.Visible And txtYearFrom.Enabled Then
         txtYearFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboMonth(1).listindex > 0 And txtYearTo.Text = "" Then
      MsgBox GetMsg(Missing_Data, "ปีที่ชำระถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtYearTo.Visible And txtYearTo.Enabled Then
         txtYearTo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboMonth(1).listindex < 1 And txtYearTo.Text <> "" Then
      MsgBox GetMsg(Missing_Data, "เดือนที่ชำระถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboMonth(1).Visible And cboMonth(1).Enabled Then
         cboMonth(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
     
   If txtYearTo.Text <> "" And Len(txtYearTo.Text) <> 4 Then
      MsgBox GetMsg(Invalid_Data, "ปีที่ชำระถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtYearTo.Visible And txtYearTo.Enabled Then
         txtYearTo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtYear.Text <> "" Then
      If Not accValidate_MonthYear_InBudgetYear_FromTo_Ex(cboMonth(0), txtYearFrom, cboMonth(1), txtYearTo, txtYear, "เดือน/ปีที่ชำระ", "เดือน/ปีที่ชำระ (ถึง)", False, eERR) Then
         mLock.UnlockUI
         If eERR = ERR_TYPE_FROM Then
            If cboMonth(0).Visible And cboMonth(0).Enabled Then
               cboMonth(0).SetFocus
            End If
         Else
            If cboMonth(1).Visible And cboMonth(1).Enabled Then
               cboMonth(1).SetFocus
            End If
         End If
         GoTo BEFORE_EXIT
      End If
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
   Dim sPAY_MONTH_FROM As String
   Dim sPAY_MONTH_TO As String
   Dim sPAY_YEAR_FROM As String
   Dim sPAY_YEAR_TO As String
   Dim sBUDGET_YEAR As String

   
   LoadData = False

   mCArray.Clear
   
   Call GetIndexOfCboBudgetMonth(cboMonth(0), sPAY_MONTH_FROM)
   Call GetIndexOfCboBudgetMonth(cboMonth(1), sPAY_MONTH_TO)
   sPAY_YEAR_FROM = txtYearFrom.Text
   sPAY_YEAR_TO = txtYearTo.Text
   sBUDGET_YEAR = txtYear.Text

   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_ID", m_DEBTOR_ID) Then GoTo BEFORE_EXIT
   
   If sBUDGET_YEAR <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   End If
   
   If sPAY_MONTH_FROM <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "PAY_MONTH_FROM", sPAY_MONTH_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If sPAY_MONTH_TO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "PAY_MONTH_TO", sPAY_MONTH_TO) Then GoTo BEFORE_EXIT
   End If
   
   If sPAY_YEAR_FROM <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "PAY_YEAR_FROM", sPAY_YEAR_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If sPAY_YEAR_TO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "PAY_YEAR_TO", sPAY_YEAR_TO) Then GoTo BEFORE_EXIT
   End If
   
               
   If Not modUtil.CallService(gSaSc, "A2_LstFatalityDebtorRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If bFormLoad Then
      If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If


   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   Set cls = New clsPipeData

   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_PAY_SEQ_NO, "PAY_SEQ_NO")
   Call cls.SetValue(COL.C_RCP_DATE, "RCP_DATE")
   Call cls.SetValue(COL.C_RCP_NO, "RCP_NO")
   Call cls.SetValue(COL.C_PAY_AMT, "PAY_AMT")
   Call cls.SetValue(COL.C_GF13_NO, "GF13_NO")
   Call cls.SetValue(COL.C_GF16_NO, "GF16_NO")
   Call cls.SetValue(COL.C_PAY_MONTH, "PAY_MONTH")
   Call cls.SetValue(COL.C_PAY_YEAR, "PAY_YEAR")
  
   For i = 0 To RowCount - 1
      pData(COL.C_REC_COUNT) = i + 1
      pData(COL.C_PAY_SEQ_NO) = cls.GetValue(COL.C_PAY_SEQ_NO)
      pData(COL.C_RCP_DATE) = ThaiDate(cls.GetValue(COL.C_RCP_DATE))
      pData(COL.C_RCP_NO) = cls.GetValue(COL.C_RCP_NO)
      pData(COL.C_PAY_AMT) = Format_Money(cls.GetValue(COL.C_PAY_AMT))
      pData(COL.C_GF13_NO) = cls.GetValue(COL.C_GF13_NO)
      pData(COL.C_GF16_NO) = cls.GetValue(COL.C_GF16_NO)
      pData(COL.C_PAY_MONTH) = cls.GetValue(COL.C_PAY_MONTH)
      pData(COL.C_PAY_YEAR) = cls.GetValue(COL.C_PAY_YEAR)
      pData(COL.C_PAY_MONTH) = LongMonthTH(pData(COL.C_PAY_MONTH))
      
      pData(COL.C_MONTH_YEAR) = pData(COL.C_PAY_MONTH) & " " & pData(COL.C_PAY_YEAR)
   
      mCArray.Add pData
   Next i
   
   txtAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "TOTAL_PAY_AMT"))
   txtBalance.Text = Format_Money(SASDGetValue(gSaSc, rcode, "BALANCE_AMT"))
   txtQty.Text = SASDGetValue(gSaSc, rcode, "REMAIN_PERIOD")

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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประจำเดือน / ปี", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเสร็จรับเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "GF (13)", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "GF (16)", 2, jgexAlignCenter)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 600)
   
   Call mCArray.Init(COL.C_COUNT)
      
   Call mCGridEx.InitObject(grdData, mCArray, , False)


   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboMonth_Click(Index As Integer)
On Error GoTo ErrHandle

   Call clearDetail
   Call DefaultYear

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition
   Call clearDetail
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   bFormLoad = False
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      Call clearDetail
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
   Else
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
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

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   bFormLoad = True

   Call initGrid
   Call SetTabIndex
   Call LoadComboBudgetMonth(cboMonth(0), , True)
   Call LoadComboBudgetMonth(cboMonth(1), , True)
   
   Call LoadData

   Call CenterForm(Me)
   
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


Private Sub txtYear_Change()
On Error GoTo ErrHandle

   Call clearDetail
   Call DefaultYear
   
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

Private Sub txtYearFrom_Change()
On Error GoTo ErrHandle

   Call clearDetail

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearFrom_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearFrom)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearTo_Change()
On Error GoTo ErrHandle
   
   Call clearDetail

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearTo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearTo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
