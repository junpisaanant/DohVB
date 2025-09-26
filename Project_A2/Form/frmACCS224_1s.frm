VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS224_1s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลใบแจ้งหนี้ค่าเช่าที่ค้างชำระ [ACCS224s]"
   ClientHeight    =   6420
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9990
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   9990
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8625
      TabIndex        =   19
      Top             =   6015
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   0
      TabIndex        =   18
      Top             =   6015
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2445
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   9945
      Begin EMS.SmartTextBox txtRentYear 
         Height          =   315
         Index           =   0
         Left            =   3750
         TabIndex        =   34
         Top             =   1980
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
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   30
         Top             =   1980
         Width           =   1635
      End
      Begin VB.ComboBox cboMonth 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   5400
         Style           =   2  'Dropdown List
         TabIndex        =   29
         Top             =   1980
         Width           =   1635
      End
      Begin VB.CommandButton cmdRenter 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   330
         Left            =   4500
         TabIndex        =   25
         Top             =   1620
         Width           =   375
      End
      Begin VB.ComboBox cboRenterType 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   24
         Top             =   1620
         Width           =   1950
      End
      Begin VB.ComboBox cboDocType 
         Height          =   315
         Left            =   5400
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   600
         Width           =   2635
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   6555
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1290
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2910
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1290
         Width           =   375
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8520
         TabIndex        =   2
         Top             =   690
         Width           =   1275
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8520
         TabIndex        =   1
         Top             =   240
         Width           =   1275
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   5400
         TabIndex        =   5
         Top             =   945
         Width           =   2625
         _ExtentX        =   4630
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
      Begin EMS.SmartTextBox txtInvDocNo 
         Height          =   315
         Left            =   1800
         TabIndex        =   6
         Top             =   945
         Width           =   2295
         _ExtentX        =   4048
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1800
         TabIndex        =   7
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
         Left            =   5400
         TabIndex        =   8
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2580
         TabIndex        =   9
         Top             =   240
         Width           =   5425
         _ExtentX        =   9578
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
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   1800
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   240
         Width           =   735
         _ExtentX        =   1296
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
         Left            =   1800
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   600
         Width           =   735
         _ExtentX        =   1296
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
      Begin EMS.SmartTextBox txtRenterName 
         Height          =   315
         Left            =   4890
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   1620
         Width           =   3150
         _ExtentX        =   5556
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
      Begin EMS.SmartTextBox txtRenterCode 
         Height          =   315
         Left            =   3750
         TabIndex        =   27
         Top             =   1620
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   5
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
      Begin EMS.SmartTextBox txtRentYear 
         Height          =   315
         Index           =   1
         Left            =   7335
         TabIndex        =   35
         Top             =   1980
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
      Begin VB.Label Label92 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ปี"
         Height          =   195
         Left            =   3405
         TabIndex        =   33
         Top             =   2040
         Width           =   285
      End
      Begin VB.Label Label94 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   4830
         TabIndex        =   32
         Top             =   2040
         Width           =   495
      End
      Begin VB.Label Label95 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ปี"
         Height          =   195
         Left            =   6975
         TabIndex        =   31
         Top             =   2040
         Width           =   285
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเช่าประจำเดือน"
         Height          =   195
         Left            =   420
         TabIndex        =   28
         Top             =   2040
         Width           =   1275
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ค่าเช่าของปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   135
         TabIndex        =   23
         Top             =   660
         Width           =   1560
      End
      Begin VB.Label lblEndDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึงวันที่"
         Height          =   195
         Left            =   4830
         TabIndex        =   17
         Top             =   1343
         Width           =   495
      End
      Begin VB.Label lblStartDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่หนังสือ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   900
         TabIndex        =   16
         Top             =   1343
         Width           =   795
      End
      Begin VB.Label lblUser 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้เช่า"
         Height          =   195
         Left            =   1335
         TabIndex        =   15
         Top             =   1680
         Width           =   360
      End
      Begin VB.Label lblDoc_NO 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบแจ้งหนี้เลขที่"
         Height          =   195
         Left            =   630
         TabIndex        =   14
         Top             =   1005
         Width           =   1065
      End
      Begin VB.Label lblDocType 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทใบแจ้งหนี้"
         Height          =   195
         Left            =   4035
         TabIndex        =   13
         Top             =   660
         Width           =   1260
      End
      Begin VB.Label lblLocation 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   660
         TabIndex        =   12
         Top             =   300
         Width           =   1035
      End
      Begin VB.Label lblBook_NO 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่หนังสือที่"
         Height          =   195
         Left            =   4380
         TabIndex        =   11
         Top             =   1005
         Width           =   945
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3495
      Left            =   30
      TabIndex        =   20
      Top             =   2490
      Width           =   9945
      _ExtentX        =   17542
      _ExtentY        =   6165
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
      FormatStyle(1)  =   "frmACCS224_1s.frx":0000
      FormatStyle(2)  =   "frmACCS224_1s.frx":00E0
      FormatStyle(3)  =   "frmACCS224_1s.frx":023C
      FormatStyle(4)  =   "frmACCS224_1s.frx":02EC
      FormatStyle(5)  =   "frmACCS224_1s.frx":03A0
      FormatStyle(6)  =   "frmACCS224_1s.frx":0478
      FormatStyle(7)  =   "frmACCS224_1s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS224_1s.frx":0550
   End
End
Attribute VB_Name = "frmACCS224_1s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS224_1s"
Private Const SCREEN_ID = "ACCS224_1s"
Private Const TITLE_NAME = "ข้อมูลใบแจ้งหนี้ค่าเช่าที่ค้างชำระ"

Private Enum COL
   C_BUDGET_YEAR
   C_RENT_MONTH
   C_DOC_DATE
   C_DOC_NO
   C_INV_DOC_NO
   C_RENTER_NAME
   C_INV_AMT
   C_PAY_AMT
   C_REMAIM_AMT
   C_COUNT
End Enum

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private bFromLoad As Boolean
Private mClsRenter As clsRenter
Private mCancel As Boolean
Private mInvDocNo As String
Private mBudgetYear As String
Private mRcpBudgetYear As String
Private mRevenueTypeId As String

Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
   mRcpBudgetYear = mBudgetYear
End Property

Public Property Let pRevenueTypeId(sVal As String)
   mRevenueTypeId = sVal
End Property

Public Property Get pBudgetYear() As String
   pBudgetYear = mBudgetYear
End Property

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

Public Property Get pInvDocNo() As String
   pInvDocNo = mInvDocNo
End Property


Private Sub DoExit()
On Error GoTo ErrHandle

   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประจำปีงบประมาณ", 6, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประจำเดือน / ปี ", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่หนังสือ ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบแจ้งหนี้เลขที่", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่แจ้งหนี้", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระแล้ว", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ค้างชำระ", 6, jgexAlignRight)
   
   m_TotalWidth = 30
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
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

Private Sub cboDocType_Click()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Click(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
   Select Case cboMonth(Index).Text
      Case JANUARY, FEBRUARY, MARCH, APRIL, MAY, JUNE, JULY, AUGUST, SEPTEMBER
               If Len(txtBudgetYear.Text) <> 4 Then GoTo BEFORE_EXIT
               If Index = 0 Then txtRentYear(0).Text = txtBudgetYear.Text
               If Index = 1 Then txtRentYear(1).Text = txtBudgetYear.Text
         
      Case OCTOBER, NOVEMBER, DECEMBER
               If Len(txtBudgetYear.Text) <> 4 Then GoTo BEFORE_EXIT
               If Index = 0 Then txtRentYear(0).Text = val(txtBudgetYear.Text) - 1
               If Index = 1 Then txtRentYear(1).Text = val(txtBudgetYear.Text) - 1
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenterType_Click()
On Error GoTo ErrHandle
   Call ClearGrid
   txtRenterCode.Text = ""
   txtRenterName.Text = ""
   txtRenterCode.tag = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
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

Private Sub cmdRenter_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call OnCmdRenterClick(txtRenterCode, txtRenterName, cboRenterType, mClsRenter)
   If mClsRenter Is Nothing Then GoTo BEFORE_EXIT
   txtRenterCode.tag = mClsRenter.gRenterID
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenter_Click")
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
   cmdSelect.Enabled = A2_LstInvoiceForRcp
   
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

Private Sub SelectData()
On Error GoTo ErrHandle
   
   Dim row As Long
   
   row = grdData.row
   
   If row < 1 Or mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   mCancel = False
   mInvDocNo = mCArray(row, COL.C_INV_DOC_NO)
   mBudgetYear = txtBudgetYear.Text
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

 
   Call SelectData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   
   Call SetUI
   
   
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim enumErr As Enum_ErrorType
   Dim strMyFr As String
   Dim strMyTo As String
   Dim mm As String
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, "ค่าเช่าของปีงบประมาณ", 4, 4, False) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtBudgetYear.Text <> "" Then
      If CInt(txtBudgetYear.Text) > CInt(mBudgetYear) Then
        MsgBox "ค่าเช่าของปีงบประมาณ ต้องไม่มากกว่าปีงบประมาณที่ลงบัญชีออกใบเสร็จฯ", vbExclamation, MSG_TITLE_EXCLAMATION
        mLock.UnlockUI
        txtBudgetYear.SetFocus
        GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Renter_Ex(cboRenterType, txtRenterCode, txtRenterName, "", , enumErr) Then
      mLock.UnlockUI
      If enumErr = ERR_TYPE_FROM Then
         cboRenterType.SetFocus
      Else
         txtRenterCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   '====== เงื่อนไข ค่าเช่าประจำปี / เดือน
         mm = ""
         strMyFr = ""
         strMyTo = ""
         If cboMonth(0).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(0), mm)
            mm = Format$(val(mm), "00")
            If txtRentYear(0).Text = "" Then
                  MsgBox GetMsg(Missing_Data, "ปี (จาก)"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtRentYear(0).Visible And txtRentYear(0).Enabled Then
                     txtRentYear(0).SetFocus
                  End If
                  GoTo BEFORE_EXIT
            End If
      
            strMyFr = Trim(txtRentYear(0).Text) & mm
         End If
      
         If cboMonth(1).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(1), mm)
            mm = Format$(val(mm), "00")
            If txtRentYear(1).Text = "" Then
                  MsgBox GetMsg(Missing_Data, "ปี (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtRentYear(1).Visible And txtRentYear(1).Enabled Then
                     txtRentYear(1).SetFocus
                  End If
                  GoTo BEFORE_EXIT
            End If
      
            strMyTo = Trim(txtRentYear(1).Text) & mm
         Else
            If cboMonth(0).Text <> "" Then
               cboMonth(1).Text = cboMonth(0).Text
               txtRentYear(1).Text = txtRentYear(0).Text
            End If
            strMyTo = strMyFr
         End If
      
         If val(strMyFr) > val(strMyTo) Then
               MsgBox "ข้อมูลค่าเช่าประจำเดือน (จาก) มากกว่า ถึง  โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If cboMonth(0).Visible And cboMonth(0).Enabled Then
                  cboMonth(0).SetFocus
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

Private Sub SetDefaultCtrl()
On Error GoTo ErrHandle
      
      
   cmdSelect.Enabled = False
   
   txtOrgCode.Text = Format_Org(gUser.org_fullcode)
   txtOrgName.Text = gUser.org_name
   
   txtBudgetYear.Text = mBudgetYear
   
   cboRenterType.listindex = 0
   cboDocType.listindex = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultCtrl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultCtrl", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   cmdSelect.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim ctrl As control
   
   For Each ctrl In Me.Controls
      Call ClearControlData(ctrl)
   Next ctrl
   
   Call ClearGrid
   Call SetDefaultCtrl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle
Dim i As Integer
Dim intBudgetYear As Integer
   mCancel = True
      
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call initGrid

   Call CenterForm(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   
   Call InitComboRenterType(cboRenterType)
   
   cboDocType.Clear
   cboDocType.AddItem "ทั้งหมด"
   cboDocType.AddItem "ใบแจ้งหนี้ค่าเช่าเครื่องจักรกล"
   cboDocType.AddItem "ใบเพิ่มหนี้ค่าเช่าเครื่องจักรกล"
   cboDocType.listindex = 0
   
   For i = 0 To cboMonth.count - 1
      cboMonth(i).Clear
      Call LoadComboMonth(cboMonth(i))
      Call cboMonth(i).AddItem("", 0)
   Next i
   
   
   
   intBudgetYear = CInt(mRcpBudgetYear)
   i = 0
   Call SetSmartTextBoxProperty(txtOrgCode, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   Call SetSmartTextBoxProperty(txtBudgetYear, i, True, eNumberOnly, 4)
   Call SetCtrlProperty(cboDocType, i)
   Call SetSmartTextBoxProperty(txtInvDocNo, i, , , 20)
   Call SetSmartTextBoxProperty(txtDocNo, i, , , 40)
   Call SetCtrlProperty(mskDate(0), i)
   Call SetCtrlProperty(cmdDate(0), i)
   Call SetCtrlProperty(mskDate(1), i)
   Call SetCtrlProperty(cmdDate(1), i)
   
   Call SetCtrlProperty(cboRenterType, i)
   Call SetCtrlProperty(txtRenterCode, i)
   Call SetCtrlProperty(cmdRenter, i)
   Call SetSmartTextBoxProperty(txtRenterName, i, True)
   Call SetCtrlProperty(cboMonth(0), i)
   Call SetSmartTextBoxProperty(txtRentYear(0), i, , eNumberOnly, 4)
   Call SetCtrlProperty(cboMonth(1), i)
   Call SetSmartTextBoxProperty(txtRentYear(1), i, , eNumberOnly, 4)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdSelect, i)
   
   Call SetDefaultCtrl
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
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

Private Sub txtDocNo_Click()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInvDocNo_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInvDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_Change()
On Error GoTo ErrHandle
   txtRenterCode.tag = ""
   txtRenterName.Text = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call OnGetRenter
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnGetRenter()
On Error GoTo ErrHandle

   If Not AccGetRenter(cboRenterType, txtRenterCode, txtRenterName, mClsRenter) Then GoTo BEFORE_EXIT
   txtRenterCode.tag = mClsRenter.gRenterID
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnGetRenter")
   err.Raise gErrhandler.LastErrNo, "OnGetRenter", gErrhandler.LastErrMsg
End Sub

Private Function A2_LstInvoiceForRcp() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   Dim eofMsg As String
   
   If gUser.ORG_CENTER = "Y" Then
      If mRevenueTypeId = "1" Then
         eofMsg = "ใบแจ้งหนี้ค่าเช่า (งานบำรุง)"
      ElseIf mRevenueTypeId = "2" Then
         eofMsg = "ใบแจ้งหนี้ค่าเช่า (งานก่อสร้าง)"
      End If
   Else
      eofMsg = ""
   End If
   
   A2_LstInvoiceForRcp = False
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstInvoiceForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , eofMsg) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData

   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_RENT_MONTH, "RENT_MONTH")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_INV_DOC_NO, "INV_DOC_NO")
   Call cls.SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.C_INV_AMT, "INV_AMT")
   Call cls.SetValue(COL.C_PAY_AMT, "PAY_AMT")
   Call cls.SetValue(COL.C_REMAIM_AMT, "REMAIM_AMT")

   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.C_COUNT) As String
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
      pData(COL.C_RENT_MONTH) = cls.GetValue(COL.C_RENT_MONTH)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_INV_DOC_NO) = cls.GetValue(COL.C_INV_DOC_NO)
      pData(COL.C_RENTER_NAME) = cls.GetValue(COL.C_RENTER_NAME)
      pData(COL.C_INV_AMT) = Format_Money(cls.GetValue(COL.C_INV_AMT))
      pData(COL.C_PAY_AMT) = Format_Money(cls.GetValue(COL.C_PAY_AMT))
      pData(COL.C_REMAIM_AMT) = Format_Money(cls.GetValue(COL.C_REMAIM_AMT))
      
      mCArray.Add pData
   Next i
   
   
   A2_LstInvoiceForRcp = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstInvoiceForRcp")
   err.Raise gErrhandler.LastErrNo, "A2_LstInvoiceForRcp", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sDocType As String
Dim sRenterType As String
Dim sMonthFrom As String
Dim sRentYyyyMmFr As String
Dim sMonthTo As String
Dim sRentYyyyMmTo As String
   
   Select Case cboDocType.listindex
      Case 0: sDocType = "A"
      Case 1: sDocType = "I"
      Case 2: sDocType = "D"
      Case Else: sDocType = "A"
   End Select
   
   Select Case cboRenterType.listindex
      Case 0: sRenterType = RENTER_TYPE_CODE_A
      Case 1: sRenterType = RENTER_TYPE_CODE_B
      Case 2: sRenterType = RENTER_TYPE_CODE_C
      Case 3: sRenterType = RENTER_TYPE_CODE_D
   End Select
   
   If cboMonth(0).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(0), sMonthFrom)
      sMonthFrom = Format$(val(sMonthFrom), "00")
      sRentYyyyMmFr = Trim(txtRentYear(0).Text) & sMonthFrom
   End If
   
   If cboMonth(1).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(1), sMonthTo)
      sMonthTo = Format$(val(sMonthTo), "00")
      sRentYyyyMmTo = Trim(txtRentYear(1).Text) & sMonthTo
   End If
         

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", sDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", sRenterType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", txtRenterCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INV_DOC_NO", txtInvDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YEAR_MONTH_FR", sRentYyyyMmFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YEAR_MONTH_TO", sRentYyyyMmTo) Then GoTo BEFORE_EXIT
   
   AddVar = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Sub txtRentYear_Change(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


